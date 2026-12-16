using System.Net;
using System.Text;
using System.Text.Json;
using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class SchemaChoiceDriftTests
{
    private const char Sep = '\u001F';

    [Fact]
    public void SchemaDiffEngine_detects_choice_drift_as_non_breaking_update()
    {
        var engine = new SchemaDiffEngine();
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            new[]
            {
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Choices: new[] { "General", "Urgent", "Blocked" }),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema(
                    "Category",
                    SharePointColumnType.Choice,
                    Required: false,
                    DefaultValue: null,
                    IsIndexed: false,
                    Choices: new[] { "General", "Urgent" }),
            });

        var plan = engine.BuildPlan(declared, existing);

        var operation = Assert.Single(plan.Operations);
        Assert.Equal(SchemaReconciliationOperationType.UpdateColumn, operation.OperationType);
        Assert.False(operation.IsBreaking);
        Assert.True(operation.IsAllowedInApplyNonBreaking);
        Assert.Equal("General" + Sep + "Urgent", operation.Details["choices.from"]);
        Assert.Equal("General" + Sep + "Urgent" + Sep + "Blocked", operation.Details["choices.to"]);
        Assert.Equal("Blocked", operation.Details["choices.added"]);
        Assert.Null(operation.Details["choices.removed"]);
        Assert.Equal("Choice", operation.Details["columnType"]);
    }

    [Fact]
    public void SchemaDiffEngine_reports_removed_choices_in_details()
    {
        var engine = new SchemaDiffEngine();
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            new[]
            {
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Choices: new[] { "General" }),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema(
                    "Category",
                    SharePointColumnType.Choice,
                    Required: false,
                    DefaultValue: null,
                    IsIndexed: false,
                    Choices: new[] { "General", "Legacy" }),
            });

        var plan = engine.BuildPlan(declared, existing);

        var operation = Assert.Single(plan.Operations);
        Assert.Equal(SchemaReconciliationOperationType.UpdateColumn, operation.OperationType);
        Assert.Equal("Legacy", operation.Details["choices.removed"]);
        Assert.Null(operation.Details["choices.added"]);
    }

    [Fact]
    public void SchemaDiffEngine_skips_choice_comparison_when_either_side_is_null()
    {
        var engine = new SchemaDiffEngine();
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            new[]
            {
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Choices: new[] { "General", "Urgent" }),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema(
                    "Category",
                    SharePointColumnType.Choice,
                    Required: false,
                    DefaultValue: null,
                    IsIndexed: false,
                    Choices: null),
            });

        var plan = engine.BuildPlan(declared, existing);

        var operation = Assert.Single(plan.Operations);
        Assert.Equal(SchemaReconciliationOperationType.NoOp, operation.OperationType);
    }

    [Fact]
    public void SchemaDiffEngine_matching_choices_produce_no_op()
    {
        var engine = new SchemaDiffEngine();
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            new[]
            {
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Choices: new[] { "General", "Urgent" }),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema(
                    "Category",
                    SharePointColumnType.Choice,
                    Required: false,
                    DefaultValue: null,
                    IsIndexed: false,
                    Choices: new[] { "General", "Urgent" }),
            });

        var plan = engine.BuildPlan(declared, existing);

        var operation = Assert.Single(plan.Operations);
        Assert.Equal(SchemaReconciliationOperationType.NoOp, operation.OperationType);
    }

    [Fact]
    public async Task GraphSchemaProvisioningAdapter_reads_choice_choices_from_live_columns()
    {
        // R2 fix (gap 10): the LIVE Graph columns shape carries "choiceChoices" as a sibling array;
        // the read side must prefer it over the nested fixture shape.
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list-id";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""
                    {
                      "value": [
                        {
                          "id": "col-1",
                          "name": "Category",
                          "columnGroup": "Custom",
                          "choice": { "choices": ["StaleFixtureValue"] },
                          "choiceChoices": ["General", "Urgent", "Blocked"],
                          "text": {}
                        }
                      ]
                    }
                    """)
                })));

        var schema = await adapter.GetCurrentSchemaAsync(
            "org-a",
            "RiskRegister",
            CancellationToken.None,
            listId: "list-id",
            enableNameFallback: false);

        Assert.NotNull(schema);
        var column = Assert.Single(schema!.Columns);
        Assert.Equal(SharePointColumnType.Choice, column.ColumnType);
        Assert.NotNull(column.Choices);
        Assert.Equal(new[] { "General", "Urgent", "Blocked" }, column.Choices);
    }

    [Fact]
    public async Task GraphSchemaProvisioningAdapter_patches_choice_choices_for_choice_drift()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list-id";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        HttpRequestMessage? captured = null;
        string? capturedBody = null;
        var responses = new Queue<HttpResponseMessage>(new HttpResponseMessage[]
        {
            // columns list (resolve column id)
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
                {
                  "value": [
                    { "id": "col-1", "name": "Category", "columnGroup": "Custom", "choice": { "choices": ["General"] }, "text": {} }
                  ]
                }
                """),
            },
            // PATCH result
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
                { "id": "col-1", "name": "Category" }
                """),
            },
        });

        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(request =>
            {
                if (request.Method == HttpMethod.Patch)
                {
                    captured = request;
                    capturedBody = request.Content?.ReadAsStringAsync().GetAwaiter().GetResult();
                }

                return responses.Dequeue();
            })));

        var operation = new SchemaReconciliationOperation(
            "RiskRegister",
            "Category",
            SchemaReconciliationOperationType.UpdateColumn,
            IsBreaking: false,
            IsAllowedInApplyNonBreaking: true,
            new Dictionary<string, string?>
            {
                ["columnType"] = "Choice",
                ["choices.from"] = "General",
                ["choices.to"] = "General" + Sep + "Urgent",
            });

        var outcome = await adapter.ExecuteAsync(
            "org-a",
            operation,
            CancellationToken.None,
            listId: "list-id",
            enableNameFallback: false);

        Assert.Equal(ProvisioningOperationStatus.Applied, outcome.Status);
        Assert.NotNull(captured);
        Assert.NotNull(capturedBody);
        using var payload = JsonDocument.Parse(capturedBody!);
        var choices = payload.RootElement
            .GetProperty("choice")
            .GetProperty("choices")
            .EnumerateArray()
            .Select(element => element.GetString())
            .ToArray();
        Assert.Equal(new[] { "General", "Urgent" }, choices);
    }

    [Fact]
    public async Task GraphSchemaProvisioningAdapter_reads_live_choice_choices_without_nested_choice_object()
    {
        // W-044: the LIVE Graph fields API (GET .../fields) does not echo the nested choice object on a
        // read; it carries the choice set as a sibling "choiceChoices" array. The read side must detect a
        // choice column from that array alone (no nested "choice" object present).
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list-id";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""
                    {
                      "value": [
                        {
                          "id": "col-1",
                          "name": "Category",
                          "columnGroup": "Custom",
                          "choiceChoices": ["General", "Urgent", "Blocked"],
                          "text": {}
                        }
                      ]
                    }
                    """)
                })));

        var schema = await adapter.GetCurrentSchemaAsync(
            "org-a",
            "RiskRegister",
            CancellationToken.None,
            listId: "list-id",
            enableNameFallback: false);

        Assert.NotNull(schema);
        var column = Assert.Single(schema!.Columns);
        Assert.Equal(SharePointColumnType.Choice, column.ColumnType);
        Assert.NotNull(column.Choices);
        Assert.Equal(new[] { "General", "Urgent", "Blocked" }, column.Choices);
    }

    [Fact]
    public async Task GraphSchemaProvisioningAdapter_handler_seam_intercepts_every_graph_call()
    {
        // W-044 test seam: the handlerOverride constructor parameter stands an injected HttpMessageHandler
        // in for the named HttpClient, so tests can exercise the adapter's wire without reworking the
        // resilience registration. The seam must intercept the columns read the same way the factory client
        // would, and the Bearer stamp must still run.
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list-id";
                options.ClientSecret = "secret";
            }, isDefault: true);
        });

        HttpRequestMessage? captured = null;
        var seamHandler = new StubHttpMessageHandler(request =>
        {
            captured = request;
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{"value":[]}"""),
            };
        });
        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{"value":[]}"""),
                })),
            seamHandler);

        var schema = await adapter.GetCurrentSchemaAsync(
            "org-a",
            "RiskRegister",
            CancellationToken.None,
            listId: "list-id",
            enableNameFallback: false);

        Assert.NotNull(schema);
        Assert.NotNull(captured);
        Assert.Equal(HttpMethod.Get, captured!.Method);
        Assert.True(captured.Headers.Authorization?.Scheme == "Bearer");
        Assert.Contains("/columns", captured.RequestUri!.AbsolutePath, StringComparison.Ordinal);
    }
}