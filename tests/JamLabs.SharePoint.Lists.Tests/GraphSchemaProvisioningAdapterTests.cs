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

public sealed class GraphSchemaProvisioningAdapterTests
{
    [Fact]
    public async Task GraphSchemaProvisioningAdapter_treats_create_list_conflict_as_idempotent_noop()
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
        });

        var responses = new Queue<HttpResponseMessage>(new[]
        {
            new HttpResponseMessage(HttpStatusCode.Conflict),
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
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
        });

        var responses = new Queue<HttpResponseMessage>(new[]
        {
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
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
    public async Task GraphSchemaProvisioningAdapter_requires_list_id_when_name_fallback_is_disabled()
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
        });

        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.OK))));

        var exception = await Assert.ThrowsAsync<InvalidOperationException>(() =>
            adapter.GetCurrentSchemaAsync(
                "org-a",
                "RiskRegister",
                CancellationToken.None,
                listId: null,
                enableNameFallback: false));

        Assert.Contains("ListId-first provisioning", exception.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public async Task GraphSchemaProvisioningAdapter_uses_explicit_list_id_for_create_column()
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
        });

        string? postUri = null;
        var adapter = new GraphSchemaProvisioningAdapter(
            registry,
            new StubTokenFactory(),
            new StubHttpClientFactory(new StubHttpMessageHandler(request =>
            {
                if (request.Method == HttpMethod.Post)
                {
                    postUri = request.RequestUri!.AbsolutePath;
                }

                return new HttpResponseMessage(HttpStatusCode.Created);
            })));

        _ = await adapter.ExecuteAsync(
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
            CancellationToken.None,
            listId: "stable-list-id",
            enableNameFallback: false);

        Assert.NotNull(postUri);
        Assert.Contains("/lists/stable-list-id/columns", postUri, StringComparison.Ordinal);
    }
}
