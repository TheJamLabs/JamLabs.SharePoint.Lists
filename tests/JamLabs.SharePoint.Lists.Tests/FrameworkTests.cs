using System.Net;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;
using JamLabs.SharePoint.Lists.Migrations;
using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Permissions;
using JamLabs.SharePoint.Lists.Provisioning;
using JamLabs.SharePoint.Lists.Recommendations;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Sync;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class FrameworkTests
{
    [Fact]
    public void MetadataProvider_discovers_model_shape()
    {
        var provider = new SharePointModelMetadataProvider();

        var metadata = provider.GetMetadata<CustomerRecord>();

        Assert.Equal("Customers", metadata.ListName);
        Assert.Single(metadata.KeyFields);
        Assert.Equal("ExternalId", metadata.KeyFields[0].FieldName);
        Assert.NotNull(metadata.ItemIdProperty);
        Assert.NotNull(metadata.ETagProperty);
        Assert.NotNull(metadata.ModifiedProperty);
    }

    [Fact]
    public void EntityMapper_round_trips_document_and_entity()
    {
        var provider = new SharePointModelMetadataProvider();
        var mapper = new SharePointEntityMapper(provider);
        var modified = DateTimeOffset.UtcNow;
        var document = new SharePointListItemDocument(
            "15",
            "\"etag\"",
            modified,
            new Dictionary<string, object?>
            {
                ["ExternalId"] = "C-42",
                ["Title"] = "Contoso",
                ["Region"] = "EMEA",
            });

        var entity = mapper.FromDocument<CustomerRecord>(document);
        var roundTrip = mapper.ToDocument(entity);

        Assert.Equal("15", entity.ItemId);
        Assert.Equal("\"etag\"", entity.ETag);
        Assert.Equal(modified, entity.Modified);
        Assert.Equal("Contoso", entity.Name);
        Assert.Equal("EMEA", entity.Region);
        Assert.Equal("C-42", roundTrip.Fields["ExternalId"]);
        Assert.Equal("Contoso", roundTrip.Fields["Title"]);
        Assert.Equal("EMEA", roundTrip.Fields["Region"]);
    }

    [Fact]
    public void OptionsValidator_rejects_multiple_credential_sources()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            ClientSecret = "secret",
            CertificateThumbprint = "thumbprint",
        };

        var result = validator.Validate(name: null, options);

        Assert.False(result.Succeeded);
        Assert.NotNull(result.Failures);
        Assert.Contains(result.Failures, failure => failure.Contains("exactly one credential source", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void OptionsValidator_accepts_managed_identity_credential_mode()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            UseManagedIdentity = true,
            ManagedIdentityClientId = "mi-client",
        };

        var result = validator.Validate(name: null, options);

        Assert.True(result.Succeeded);
    }

    [Fact]
    public void OptionsValidator_accepts_certificate_credential_mode()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificateThumbprint = "thumbprint",
        };

        var result = validator.Validate(name: null, options);

        Assert.True(result.Succeeded);
    }

    [Fact]
    public async Task SyncEngine_uses_last_writer_wins_and_mirrors_missing_items()
    {
        var leftSeed = new[]
        {
            new CustomerRecord { ExternalId = "C-1", Name = "Contoso Old", Region = "EMEA", Modified = DateTimeOffset.Parse("2024-01-01T00:00:00Z") },
            new CustomerRecord { ExternalId = "C-3", Name = "Northwind", Region = "US", Modified = DateTimeOffset.Parse("2024-01-03T00:00:00Z") },
        };
        var rightSeed = new[]
        {
            new CustomerRecord { ExternalId = "C-1", Name = "Contoso New", Region = "EMEA", Modified = DateTimeOffset.Parse("2024-02-01T00:00:00Z") },
            new CustomerRecord { ExternalId = "C-2", Name = "Fabrikam", Region = "APAC", Modified = DateTimeOffset.Parse("2024-01-15T00:00:00Z") },
        };

        var left = new InMemorySyncEndpoint<CustomerRecord>(leftSeed, item => item.ExternalId);
        var right = new InMemorySyncEndpoint<CustomerRecord>(rightSeed, item => item.ExternalId);
        var engine = new SharePointSyncEngine();

        var report = await engine.SynchronizeAsync(
            left,
            right,
            new SyncOptions<CustomerRecord>(
                item => item.ExternalId,
                EqualityComparer: (a, b) => a.ExternalId == b.ExternalId && a.Name == b.Name && a.Region == b.Region && a.Modified == b.Modified,
                ModifiedSelector: item => item.Modified));

        Assert.Single(report.UpdatedLeft);
        Assert.Single(report.AddedToLeft);
        Assert.Single(report.AddedToRight);
        Assert.Single(report.Conflicts);
        Assert.Contains(left.Items, item => item.ExternalId == "C-1" && item.Name == "Contoso New");
        Assert.Contains(left.Items, item => item.ExternalId == "C-2");
        Assert.Contains(right.Items, item => item.ExternalId == "C-3");
    }

    [Fact]
    public void IndexRecommendationService_ranks_non_indexed_query_hotspots()
    {
        var service = new IndexRecommendationService(new SharePointModelMetadataProvider());

        var recommendations = service.RecommendFor<CustomerRecord>(
            new[]
            {
                new SharePointQueryObservation("Region", UsedForFilter: true, Occurrences: 4),
                new SharePointQueryObservation("Title", UsedForSort: true, Occurrences: 2),
                new SharePointQueryObservation("ExternalId", UsedForFilter: true, Occurrences: 10),
            });

        Assert.Equal(2, recommendations.Count);
        Assert.Equal("Region", recommendations[0].FieldName);
        Assert.DoesNotContain(recommendations, recommendation => recommendation.FieldName == "ExternalId");
    }

    [Fact]
    public void IndexRecommendationService_detects_index_drift_and_noncompliant_query_patterns()
    {
        var service = new IndexRecommendationService(new SharePointModelMetadataProvider());
        var currentSchema = new ExistingListSchema(
            "Customers",
            new[]
            {
                new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("ExternalId", SharePointColumnType.Text, Required: true, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("LegacyCode", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: true),
            });
        var observations = new[]
        {
            new SharePointQueryObservation("Region", UsedForFilter: true, Occurrences: 6),
            new SharePointQueryObservation("Title", UsedForSort: true, Occurrences: 1),
        };

        var findings = service.AnalyzeDriftFor<CustomerRecord>(currentSchema, observations);

        Assert.Contains(findings, finding => finding.Kind == IndexDriftKind.MissingIndex && finding.FieldName == "ExternalId");
        Assert.Contains(findings, finding => finding.Kind == IndexDriftKind.StaleIndex && finding.FieldName == "LegacyCode");
        Assert.Contains(findings, finding => finding.Kind == IndexDriftKind.NonCompliantQueryPattern && finding.FieldName == "Region");
    }

    [Fact]
    public void ExpirationMonitor_aggregates_alerts_per_org()
    {
        var monitor = new ExpirationMonitor(CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
                options.ClientSecretExpiresOn = new DateTimeOffset(2026, 7, 1, 0, 0, 0, TimeSpan.Zero);
                options.ExpirationWarningDays = 10;
            });
            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
                options.ClientSecretExpiresOn = new DateTimeOffset(2026, 9, 1, 0, 0, 0, TimeSpan.Zero);
                options.ExpirationWarningDays = 10;
            }, isDefault: true);
        }));

        var alerts = monitor.GetAllAlerts(new DateTimeOffset(2026, 6, 27, 0, 0, 0, TimeSpan.Zero));

        Assert.Single(alerts["org-a"]);
        Assert.Empty(alerts["org-b"]);
    }

    [Fact]
    public void ExpirationMonitor_emits_managed_identity_health_signal()
    {
        var monitor = new ExpirationMonitor(CreateRegistry(builder =>
        {
            builder.AddOrganization("org-mi", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.UseManagedIdentity = true;
            }, isDefault: true);
        }));

        var alerts = monitor.GetAlerts("org-mi");

        Assert.Contains(alerts, alert => alert.Code == "managed-identity-enabled");
    }

    [Fact]
    public void EntraValidator_reports_per_org_secret_expiry_issues()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
            }, isDefault: true);
        });
        var validator = new EntraApplicationConfigurationValidator(registry, new ExpirationMonitor(registry));

        var report = validator.Validate("org-a");

        Assert.Equal("org-a", report.OrganizationKey);
        Assert.Contains(report.Issues, issue => issue.Code == "secret-expiry-missing");
    }

    [Fact]
    public void DependencyInjection_supports_default_and_org_keyed_repositories()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
            });

            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
            }, isDefault: true);
        });

        using var provider = services.BuildServiceProvider();
        var defaultRepository = provider.GetRequiredService<SharePointListRepository<CustomerRecord>>();
        var factory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
        var orgARepository = factory.Create<CustomerRecord>("org-a");

        Assert.Equal("org-b", defaultRepository.OrganizationKey);
        Assert.Equal("org-a", orgARepository.OrganizationKey);
    }

    [Fact]
    public void RepositoryFactory_resolves_typed_list_binding_by_org_and_model()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "default-list";
                options.ClientSecret = "secret-a";
            }, isDefault: true);

            builder.AddTypedList<CustomerRecord>("org-a", "customers-list");
            builder.AddTypedList<AuditRecord>("org-a", "audits-list");
        });

        using var provider = services.BuildServiceProvider();
        var factory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
        var customerRepository = factory.Create<CustomerRecord>("org-a");
        var auditRepository = factory.Create<AuditRecord>("org-a");

        Assert.Equal("customers-list", customerRepository.ListId);
        Assert.Equal("audits-list", auditRepository.ListId);
    }

    [Fact]
    public void RepositoryFactory_allows_explicit_list_override()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "default-list";
                options.ClientSecret = "secret-a";
            }, isDefault: true);

            builder.AddTypedList<CustomerRecord>("org-a", "customers-list");
        });

        using var provider = services.BuildServiceProvider();
        var factory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
        var repository = factory.Create<CustomerRecord>("org-a", "tenant-specific-list");

        Assert.Equal("tenant-specific-list", repository.ListId);
    }

    [Fact]
    public void Default_repository_requires_default_org_registration()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
            });

            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
            });
        });

        using var provider = services.BuildServiceProvider();

        var exception = Assert.Throws<InvalidOperationException>(
            () => provider.GetRequiredService<SharePointListRepository<CustomerRecord>>());

        Assert.Contains("No default SharePoint organization", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task MigrationExecutor_runs_ordered_steps_and_records_history()
    {
        var executionOrder = new List<string>();
        var historyStore = new InMemoryMigrationHistoryStore();
        var metrics = new RecordingMetricsEmitter();
        var executor = new MigrationExecutor(new AllowAllMigrationApprovalPolicy(), historyStore, metrics);
        var context = new SchemaMigrationContext("org-a", "RiskRegister", "RiskRecord", "v1", "v2");
        var steps = new[]
        {
            new SchemaMigrationStep("step-2", 2, "Second", IsDestructive: false, async ct =>
            {
                ct.ThrowIfCancellationRequested();
                executionOrder.Add("step-2");
                await Task.CompletedTask;
            }),
            new SchemaMigrationStep("step-1", 1, "First", IsDestructive: false, async ct =>
            {
                ct.ThrowIfCancellationRequested();
                executionOrder.Add("step-1");
                await Task.CompletedTask;
            }),
        };

        var result = await executor.ExecuteAsync(context, steps, CancellationToken.None);
        var history = await historyStore.GetHistoryAsync("org-a", "RiskRegister", CancellationToken.None);

        Assert.True(result.Succeeded);
        Assert.Equal(new[] { "step-1", "step-2" }, executionOrder);
        Assert.Equal(2, result.Steps.Count);
        Assert.Single(history);
        Assert.Equal("v2", history[0].ToVersion);
        Assert.Single(metrics.MigrationOutcomes);
        Assert.True(metrics.MigrationOutcomes[0].Succeeded);
    }

    [Fact]
    public async Task MigrationExecutor_blocks_destructive_steps_without_approval()
    {
        var historyStore = new InMemoryMigrationHistoryStore();
        var executor = new MigrationExecutor(new DenyDestructiveMigrationApprovalPolicy(), historyStore, new RecordingMetricsEmitter());
        var context = new SchemaMigrationContext("org-a", "RiskRegister", "RiskRecord", "v1", "v3");
        var steps = new[]
        {
            new SchemaMigrationStep("step-safe", 1, "Safe", IsDestructive: false, ct => Task.CompletedTask),
            new SchemaMigrationStep("step-destructive", 2, "Drop column", IsDestructive: true, ct => Task.CompletedTask),
        };

        var result = await executor.ExecuteAsync(context, steps, CancellationToken.None);

        Assert.False(result.Succeeded);
        Assert.Contains(result.Errors, error => error.Contains("not approved", StringComparison.OrdinalIgnoreCase));
        Assert.Contains("step-safe", result.RollbackGuidance, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task PermissionValidator_reports_granted_state_in_readonly_mode()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });
        var validator = new GraphPermissionValidator(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.OK))),
            new RecordingDiagnosticsEmitter());

        var result = await validator.ValidateAsync("org-a", PermissionValidationMode.ReadOnlyValidation, CancellationToken.None);

        Assert.Equal(2, result.Count);
        Assert.All(result, item => Assert.Equal(PermissionStateOutcome.Granted, item.Outcome));
    }

    [Fact]
    public async Task PermissionValidator_apply_mode_attempts_assignment_and_revalidates()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var requestLog = new List<(HttpMethod Method, string Uri)>();
        var responses = new Queue<HttpStatusCode>(new[]
        {
            HttpStatusCode.Forbidden, // initial site probe
            HttpStatusCode.Forbidden, // initial list probe
            HttpStatusCode.Created, // site assignment
            HttpStatusCode.Created, // list assignment
            HttpStatusCode.OK, // final site probe
            HttpStatusCode.OK, // final list probe
        });
        var validator = new GraphPermissionValidator(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(request =>
            {
                requestLog.Add((request.Method, request.RequestUri!.AbsolutePath));
                return new HttpResponseMessage(responses.Dequeue());
            })),
            new RecordingDiagnosticsEmitter());

        var result = await validator.ValidateAsync("org-a", PermissionValidationMode.ApplyAndValidate, CancellationToken.None);

        Assert.Equal(3, result.Count);
        Assert.Equal(PermissionStateOutcome.Granted, result[0].Outcome);
        Assert.Equal(PermissionStateOutcome.Granted, result[1].Outcome);
        Assert.Equal(PermissionStateOutcome.Granted, result[2].Outcome);
        Assert.Contains(requestLog, request => request.Method == HttpMethod.Post && request.Uri.EndsWith("/sites/site/permissions", StringComparison.Ordinal));
        Assert.Contains(requestLog, request => request.Method == HttpMethod.Post && request.Uri.EndsWith("/sites/site/lists/list/permissions", StringComparison.Ordinal));
    }

    [Fact]
    public async Task PermissionValidator_retries_assignment_with_legacy_payload_when_v2_is_rejected()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var responseCodes = new Queue<HttpStatusCode>(new[]
        {
            HttpStatusCode.Forbidden, // initial site probe
            HttpStatusCode.Forbidden, // initial list probe
            HttpStatusCode.BadRequest, // site assign v2
            HttpStatusCode.Created, // site assign legacy
            HttpStatusCode.BadRequest, // list assign v2
            HttpStatusCode.Created, // list assign legacy
            HttpStatusCode.OK, // final site probe
            HttpStatusCode.OK, // final list probe
        });
        var postCount = 0;
        var validator = new GraphPermissionValidator(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(request =>
            {
                if (request.Method == HttpMethod.Post)
                {
                    postCount++;
                }

                return new HttpResponseMessage(responseCodes.Dequeue());
            })),
            new RecordingDiagnosticsEmitter());

        var result = await validator.ValidateAsync("org-a", PermissionValidationMode.ApplyAndValidate, CancellationToken.None);

        Assert.Equal(PermissionStateOutcome.Granted, result[2].Outcome);
        Assert.Equal(4, postCount);
    }

    [Fact]
    public async Task PermissionValidator_reports_token_acquisition_failure()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var diagnostics = new RecordingDiagnosticsEmitter();
        var validator = new GraphPermissionValidator(
            registry,
            new FailingTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.OK))),
            diagnostics);

        var result = await validator.ValidateAsync("org-a", PermissionValidationMode.ReadOnlyValidation, CancellationToken.None);

        Assert.Single(result);
        Assert.Equal("token", result[0].Scope);
        Assert.Equal(PermissionStateOutcome.Partial, result[0].Outcome);
        Assert.Contains("Token acquisition failed", result[0].Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains(
            diagnostics.Events,
            e => e.OperationName == "permissions.token.acquire" &&
                 e.ErrorCategory == FrameworkErrorCategory.Configuration);
    }

    [Fact]
    public async Task PermissionValidator_categorizes_unauthorized_token_failure_as_authorization()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var diagnostics = new RecordingDiagnosticsEmitter();
        var validator = new GraphPermissionValidator(
            registry,
            new UnauthorizedTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.OK))),
            diagnostics);

        var result = await validator.ValidateAsync("org-a", PermissionValidationMode.ReadOnlyValidation, CancellationToken.None);

        Assert.Single(result);
        Assert.Equal(PermissionStateOutcome.Partial, result[0].Outcome);
        Assert.Contains(
            diagnostics.Events,
            e => e.OperationName == "permissions.token.acquire" &&
                 e.ErrorCategory == FrameworkErrorCategory.Authorization);
    }

    [Fact]
    public void SchemaDiffEngine_builds_machine_readable_reconciliation_plan()
    {
        var engine = new SchemaDiffEngine();
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            new[]
            {
                new ColumnSchemaDefinition("Title", SharePointColumnType.Text),
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Required: true, DefaultValue: "General", IsIndexed: true),
                new ColumnSchemaDefinition("Score", SharePointColumnType.Number),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("Category", SharePointColumnType.Choice, Required: false, DefaultValue: null, IsIndexed: false),
            });

        var plan = engine.BuildPlan(declared, existing);

        Assert.Equal("RiskRegister", plan.DeclaredSchema.ListName);
        Assert.Equal(3, plan.Operations.Count);
        Assert.Contains(plan.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.NoOp &&
            operation.ColumnName == "Title");
        Assert.Contains(plan.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.CreateColumn &&
            operation.ColumnName == "Score" &&
            operation.IsAllowedInApplyNonBreaking);
        Assert.Contains(plan.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.Conflict &&
            operation.ColumnName == "Category" &&
            operation.IsBreaking);
    }

    [Fact]
    public async Task ProvisioningOrchestrator_honors_validate_and_nonbreaking_execution_modes()
    {
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v3",
            new[]
            {
                new ColumnSchemaDefinition("Title", SharePointColumnType.Text),
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Required: true),
                new ColumnSchemaDefinition("Region", SharePointColumnType.Text),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("Category", SharePointColumnType.Choice, Required: false, DefaultValue: null, IsIndexed: false),
            });

        var inventoryProvider = new StaticSchemaInventoryProvider(existing);
        var executor = new RecordingProvisioningOperationExecutor();
        var metrics = new RecordingMetricsEmitter();
        var orchestrator = new ProvisioningOrchestrator(
            inventoryProvider,
            new SchemaDiffEngine(),
            executor,
            new RecordingDiagnosticsEmitter(),
            metrics);

        var validateOnlyResult = await orchestrator.ReconcileAsync(
            "org-a",
            declared,
            ProvisioningExecutionMode.ValidateOnly,
            CancellationToken.None);

        Assert.Empty(executor.ExecutedOperations);
        Assert.Contains(validateOnlyResult.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.CreateColumn &&
            operation.Status == ProvisioningOperationStatus.Skipped);
        Assert.Contains(validateOnlyResult.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.Conflict &&
            operation.Status == ProvisioningOperationStatus.Conflict);

        var applyNonBreakingResult = await orchestrator.ReconcileAsync(
            "org-a",
            declared,
            ProvisioningExecutionMode.ApplyNonBreaking,
            CancellationToken.None);

        Assert.Single(executor.ExecutedOperations);
        Assert.Equal("Region", executor.ExecutedOperations[0].ColumnName);
        Assert.Contains(applyNonBreakingResult.Operations, operation =>
            operation.ColumnName == "Region" &&
            operation.Status == ProvisioningOperationStatus.Applied &&
            operation.CorrelationId is not null);
        Assert.Contains(applyNonBreakingResult.Operations, operation =>
            operation.ColumnName == "Category" &&
            operation.Status == ProvisioningOperationStatus.Conflict);
        Assert.Equal(2, metrics.ProvisioningDrifts.Count);
        Assert.All(metrics.ProvisioningDrifts, metric => Assert.True(metric.PendingOperationCount > 0));
    }

    [Fact]
    public async Task GraphSchemaProvisioningAdapter_treats_create_list_conflict_as_idempotent_noop()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "default-list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var responses = new Queue<HttpResponseMessage>(new[]
        {
            new HttpResponseMessage(HttpStatusCode.Conflict),
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = CreateJsonContent("""
                {
                  "value": [
                    { "id": "resolved-list-id", "displayName": "RiskRegister" }
                  ]
                }
                """),
            },
        });
        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ => responses.Dequeue())));

        var outcome = await adapter.ExecuteAsync(
            "org-a",
            new SchemaReconciliationOperation(
                "RiskRegister",
                ColumnName: null,
                SchemaReconciliationOperationType.CreateList,
                IsBreaking: false,
                IsAllowedInApplyNonBreaking: true,
                new Dictionary<string, string?>()),
            CancellationToken.None);

        Assert.Equal(ProvisioningOperationStatus.NoOp, outcome.Status);
        Assert.Contains("already exists", outcome.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task GraphSchemaProvisioningAdapter_treats_create_column_conflict_as_idempotent_noop()
    {
        var registry = CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "default-list";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var responses = new Queue<HttpResponseMessage>(new[]
        {
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = CreateJsonContent("""
                {
                  "value": [
                    { "id": "resolved-list-id", "displayName": "RiskRegister" }
                  ]
                }
                """),
            },
            new HttpResponseMessage(HttpStatusCode.Conflict),
        });
        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ => responses.Dequeue())));

        var outcome = await adapter.ExecuteAsync(
            "org-a",
            new SchemaReconciliationOperation(
                "RiskRegister",
                ColumnName: "Region",
                SchemaReconciliationOperationType.CreateColumn,
                IsBreaking: false,
                IsAllowedInApplyNonBreaking: true,
                new Dictionary<string, string?>
                {
                    ["columnType"] = "Text",
                    ["required"] = "false",
                    ["isIndexed"] = "false",
                }),
            CancellationToken.None);

        Assert.Equal(ProvisioningOperationStatus.NoOp, outcome.Status);
        Assert.Contains("already exists", outcome.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task GraphListClient_returns_items_from_single_page_response()
    {
        var client = CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = CreateJsonContent("""
                    {
                      "value": [
                        {
                          "id": "1",
                          "eTag": "\"etag-1\"",
                          "lastModifiedDateTime": "2026-06-27T00:00:00Z",
                          "fields": {
                            "Title": "One"
                          }
                        }
                      ]
                    }
                    """)
                }));

        var items = await client.GetItemsAsync(CancellationToken.None);

        Assert.Single(items);
        Assert.Equal("1", items[0].ItemId);
        Assert.Equal("One", items[0].Fields["Title"]?.ToString());
    }

    [Fact]
    public async Task GraphListClient_follows_odata_nextLink_until_all_pages_are_read()
    {
        var requests = new List<HttpRequestMessage>();
        var client = CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                requests.Add(request);

                if (request.RequestUri!.AbsoluteUri == "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$expand=fields")
                {
                    return new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = CreateJsonContent("""
                        {
                          "@odata.nextLink": "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$skiptoken=page2",
                          "value": [
                            {
                              "id": "1",
                              "eTag": "\"etag-1\"",
                              "lastModifiedDateTime": "2026-06-27T00:00:00Z",
                              "fields": {
                                "Title": "One"
                              }
                            }
                          ]
                        }
                        """)
                    };
                }

                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = CreateJsonContent("""
                    {
                      "value": [
                        {
                          "id": "2",
                          "eTag": "\"etag-2\"",
                          "lastModifiedDateTime": "2026-06-28T00:00:00Z",
                          "fields": {
                            "Title": "Two"
                          }
                        }
                      ]
                    }
                    """)
                };
            }));

        var items = await client.GetItemsAsync(CancellationToken.None);

        Assert.Equal(2, items.Count);
        Assert.Equal(new[] { "1", "2" }, items.Select(item => item.ItemId).ToArray());
        Assert.Equal(2, requests.Count);
        Assert.All(requests, request => Assert.Equal("Bearer", request.Headers.Authorization?.Scheme));
        Assert.All(requests, request => Assert.Equal("token", request.Headers.Authorization?.Parameter));
    }

    [Fact]
    public async Task GraphListClient_emits_graph_request_metrics()
    {
        var metrics = new RecordingMetricsEmitter();
        var httpClient = new HttpClient(new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.OK)
        {
            Content = CreateJsonContent("""{ "value": [] }"""),
        }))
        {
            BaseAddress = new Uri("https://graph.microsoft.com/v1.0/"),
        };
        var client = new GraphSharePointListClient(
            httpClient,
            new SharePointListOptions
            {
                TenantId = "tenant-a",
                ClientId = "client-a",
                SiteId = "site-a",
                ListId = "list-a",
                ClientSecret = "secret-a",
                BaseUrl = "https://graph.microsoft.com/v1.0",
            },
            "org-a",
            new StubGraphAccessTokenProvider(),
            metrics);

        _ = await client.GetItemsAsync(CancellationToken.None);

        Assert.Single(metrics.GraphRequests);
        Assert.True(metrics.GraphRequests[0].Succeeded);
        Assert.Equal("org-a", metrics.GraphRequests[0].OrganizationKey);
    }

    private static ISharePointConfigurationRegistry CreateRegistry(Action<SharePointConfigurationBuilder> configure)
    {
        var builder = new SharePointConfigurationBuilder();
        configure(builder);
        return new SharePointConfigurationRegistry(builder.Build(), new SharePointListOptionsValidator());
    }

    private static GraphSharePointListClient CreateGraphListClient(
        IGraphAccessTokenProvider accessTokenProvider,
        HttpMessageHandler handler)
    {
        var httpClient = new HttpClient(handler)
        {
            BaseAddress = new Uri("https://graph.microsoft.com/v1.0/"),
        };

        return new GraphSharePointListClient(
            httpClient,
            new SharePointListOptions
            {
                TenantId = "tenant-a",
                ClientId = "client-a",
                SiteId = "site-a",
                ListId = "list-a",
                ClientSecret = "secret-a",
                BaseUrl = "https://graph.microsoft.com/v1.0",
            },
            "org-a",
            accessTokenProvider,
            new RecordingMetricsEmitter());
    }

    private static StringContent CreateJsonContent(string json) =>
        new(json, Encoding.UTF8, "application/json");

    private sealed class InMemorySyncEndpoint<T> : ISyncEndpoint<T>
    {
        private readonly Func<T, string> _keySelector;
        private readonly Dictionary<string, T> _items;

        public InMemorySyncEndpoint(IEnumerable<T> seed, Func<T, string> keySelector)
        {
            _keySelector = keySelector;
            _items = seed.ToDictionary(keySelector, StringComparer.OrdinalIgnoreCase);
        }

        public IReadOnlyCollection<T> Items => _items.Values.ToArray();

        public Task<IReadOnlyList<T>> GetAllAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult<IReadOnlyList<T>>(_items.Values.ToArray());
        }

        public Task<T> UpsertAsync(T item, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            _items[_keySelector(item)] = item;
            return Task.FromResult(item);
        }

        public Task DeleteAsync(T item, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            _items.Remove(_keySelector(item));
            return Task.CompletedTask;
        }
    }

    private sealed class StubGraphAccessTokenProvider : IGraphAccessTokenProvider
    {
        public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken) => Task.FromResult("token");
    }

    private sealed class StubHttpMessageHandler : HttpMessageHandler
    {
        private readonly Func<HttpRequestMessage, HttpResponseMessage> _handler;

        public StubHttpMessageHandler(Func<HttpRequestMessage, HttpResponseMessage> handler)
        {
            _handler = handler;
        }

        protected override Task<HttpResponseMessage> SendAsync(HttpRequestMessage request, CancellationToken cancellationToken)
        {
            var response = _handler(request);
            response.RequestMessage = request;
            return Task.FromResult(response);
        }
    }

    private sealed class StaticSchemaInventoryProvider : ISchemaInventoryProvider
    {
        private readonly ExistingListSchema? _schema;

        public StaticSchemaInventoryProvider(ExistingListSchema? schema)
        {
            _schema = schema;
        }

        public Task<ExistingListSchema?> GetCurrentSchemaAsync(
            string organizationKey,
            string listName,
            CancellationToken cancellationToken)
        {
            _ = organizationKey;
            _ = listName;
            cancellationToken.ThrowIfCancellationRequested();
            return Task.FromResult(_schema);
        }
    }

    private sealed class RecordingProvisioningOperationExecutor : IProvisioningOperationExecutor
    {
        private int _correlationCounter;

        public List<SchemaReconciliationOperation> ExecutedOperations { get; } = new();

        public Task<ProvisioningExecutionOutcome> ExecuteAsync(
            string organizationKey,
            SchemaReconciliationOperation operation,
            CancellationToken cancellationToken)
        {
            _ = organizationKey;
            cancellationToken.ThrowIfCancellationRequested();
            ExecutedOperations.Add(operation);
            _correlationCounter++;

            return Task.FromResult(new ProvisioningExecutionOutcome(
                ProvisioningOperationStatus.Applied,
                $"corr-{_correlationCounter}",
                "Applied in test executor."));
        }
    }

    private sealed class AllowAllMigrationApprovalPolicy : IMigrationApprovalPolicy
    {
        public ValueTask<bool> ApproveAsync(
            SchemaMigrationContext context,
            SchemaMigrationStep step,
            CancellationToken cancellationToken)
        {
            _ = context;
            _ = step;
            cancellationToken.ThrowIfCancellationRequested();
            return ValueTask.FromResult(true);
        }
    }

    private sealed class StubTokenFactory : IGraphAccessTokenProviderFactory
    {
        public IGraphAccessTokenProvider Create(string organizationKey)
        {
            _ = organizationKey;
            return new StubGraphAccessTokenProvider();
        }
    }

    private sealed class FailingTokenFactory : IGraphAccessTokenProviderFactory
    {
        public IGraphAccessTokenProvider Create(string organizationKey)
        {
            _ = organizationKey;
            return new FailingGraphAccessTokenProvider();
        }
    }

    private sealed class FailingGraphAccessTokenProvider : IGraphAccessTokenProvider
    {
        public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            throw new InvalidOperationException("simulated token acquisition failure");
        }
    }

    private sealed class UnauthorizedTokenFactory : IGraphAccessTokenProviderFactory
    {
        public IGraphAccessTokenProvider Create(string organizationKey)
        {
            _ = organizationKey;
            return new UnauthorizedGraphAccessTokenProvider();
        }
    }

    private sealed class UnauthorizedGraphAccessTokenProvider : IGraphAccessTokenProvider
    {
        public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            throw new UnauthorizedAccessException("simulated unauthorized token failure");
        }
    }

    private sealed class StubHttpClientFactory : IHttpClientFactory
    {
        private readonly HttpMessageHandler _handler;

        public StubHttpClientFactory(HttpMessageHandler handler)
        {
            _handler = handler;
        }

        public HttpClient CreateClient(string name)
        {
            _ = name;
            return new HttpClient(_handler, disposeHandler: false)
            {
                BaseAddress = new Uri("https://graph.microsoft.com/v1.0/"),
            };
        }
    }

    private sealed class RecordingDiagnosticsEmitter : IDiagnosticsEmitter
    {
        public List<DiagnosticsEvent> Events { get; } = new();

        public ValueTask EmitAsync(DiagnosticsEvent diagnosticsEvent, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            Events.Add(diagnosticsEvent);
            return ValueTask.CompletedTask;
        }
    }

    private sealed class RecordingMetricsEmitter : IMetricsEmitter
    {
        public List<GraphRequestMetric> GraphRequests { get; } = new();

        public List<ProvisioningDriftMetric> ProvisioningDrifts { get; } = new();

        public List<MigrationOutcomeMetric> MigrationOutcomes { get; } = new();

        public ValueTask EmitGraphRequestAsync(GraphRequestMetric metric, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            GraphRequests.Add(metric);
            return ValueTask.CompletedTask;
        }

        public ValueTask EmitProvisioningDriftAsync(ProvisioningDriftMetric metric, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            ProvisioningDrifts.Add(metric);
            return ValueTask.CompletedTask;
        }

        public ValueTask EmitMigrationOutcomeAsync(MigrationOutcomeMetric metric, CancellationToken cancellationToken)
        {
            cancellationToken.ThrowIfCancellationRequested();
            MigrationOutcomes.Add(metric);
            return ValueTask.CompletedTask;
        }
    }

    [SharePointList("Customers")]
    private sealed class CustomerRecord
    {
        [SharePointItemId]
        public string? ItemId { get; set; }

        [SharePointETag]
        public string? ETag { get; set; }

        [SharePointModified]
        public DateTimeOffset? Modified { get; set; }

        [SharePointField("ExternalId", IsKey = true, IsIndexed = true, IsFilterable = true)]
        public string ExternalId { get; set; } = string.Empty;

        [SharePointField("Title", IsSortable = true)]
        public string Name { get; set; } = string.Empty;

        [SharePointField("Region", IsFilterable = true)]
        public string Region { get; set; } = string.Empty;
    }

    [SharePointList("Audits")]
    private sealed class AuditRecord
    {
        [SharePointItemId]
        public string? ItemId { get; set; }

        [SharePointField("Title")]
        public string Title { get; set; } = string.Empty;
    }
}
