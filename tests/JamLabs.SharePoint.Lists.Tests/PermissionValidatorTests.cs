using System.Net;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Coordination;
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
using JamLabs.SharePoint.Lists.Status;
using JamLabs.SharePoint.Lists.Sync;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class PermissionValidatorTests
{
    [Fact]
    public async Task PermissionValidator_reports_granted_state_in_readonly_mode()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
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
    public async Task AggregatePermissionValidator_validates_all_typed_list_bindings_with_mixed_outcomes()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "default-list";
                options.ClientSecret = "secret";
            }, isDefault: true);
            builder.AddTypedList<CustomerRecord>("org-a", "list-1");
            builder.AddTypedList<AuditRecord>("org-a", "list-2");
        });

        var validator = new GraphPermissionValidator(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(request =>
            {
                var uri = request.RequestUri!.AbsoluteUri;
                if (uri.Contains("/lists/list-2", StringComparison.Ordinal))
                {
                    return new HttpResponseMessage(HttpStatusCode.Forbidden);
                }

                return new HttpResponseMessage(HttpStatusCode.OK);
            })),
            new RecordingDiagnosticsEmitter());

        var results = await validator.ValidateAllAsync(
            "org-a",
            PermissionValidationMode.ReadOnlyValidation,
            explicitTargets: null,
            CancellationToken.None);

        Assert.Equal(2, results.Count);
        Assert.Contains(results, item => item.ListId == "list-1");
        Assert.Contains(results, item => item.ListId == "list-2");
        Assert.Contains(results, item => item.Outcome == PermissionStateOutcome.Granted);
        Assert.Contains(results, item => item.Outcome == PermissionStateOutcome.Missing);
    }

    [Fact]
    public async Task PermissionValidator_apply_mode_reports_manual_assignment_required()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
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
        var validator = new GraphPermissionValidator(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(request =>
            {
                requestLog.Add((request.Method, request.RequestUri!.AbsolutePath));
                return new HttpResponseMessage(HttpStatusCode.Forbidden);
            })),
            new RecordingDiagnosticsEmitter());

        var result = await validator.ValidateAsync("org-a", PermissionValidationMode.ApplyAndValidate, CancellationToken.None);

        // ApplyAndValidate no longer performs assignment — it only validates and reports that assignment is manual.
        Assert.Equal(3, result.Count);
        Assert.Equal(PermissionStateOutcome.Missing, result[0].Outcome); // site probe
        Assert.Equal(PermissionStateOutcome.Missing, result[1].Outcome); // list probe
        Assert.Equal(PermissionStateOutcome.Partial, result[2].Outcome); // assignment result
        Assert.Contains("manual", result[2].Message, StringComparison.OrdinalIgnoreCase);
        Assert.Contains("deployment-runbook", result[2].Message, StringComparison.OrdinalIgnoreCase);
        
        // No POST requests should be made — assignment is manual, not automated.
        Assert.DoesNotContain(requestLog, request => request.Method == HttpMethod.Post);
    }

    [Fact]
    public async Task PermissionValidator_reports_token_acquisition_failure()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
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
        var registry = TestHelpers.CreateRegistry(builder =>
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
}
