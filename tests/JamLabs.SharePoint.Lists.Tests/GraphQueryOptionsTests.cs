using System.Net;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Repositories;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class GraphQueryOptionsTests
{
    [Fact]
    public async Task GetItemsAsync_builds_query_with_top_select_orderby_filter()
    {
        HttpRequestMessage? captured = null;
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                captured = request;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [] }""")
                };
            }));

        var query = new GraphItemQueryOptions(
            Top: 25,
            Select: new[] { "Title", "fields/Region" },
            OrderBy: "fields/Title desc",
            Filter: "fields/Region eq 'EMEA'");

        await client.GetItemsAsync(query, CancellationToken.None);

        Assert.NotNull(captured);
        var uri = captured!.RequestUri!.Query;
        Assert.Contains("$expand=fields", uri, StringComparison.Ordinal);
        Assert.Contains("$top=25", uri, StringComparison.Ordinal);
        Assert.Contains("$select=fields/Title,fields/Region", uri, StringComparison.Ordinal);
        Assert.Contains("$orderby=fields/Title%20desc", uri, StringComparison.Ordinal);
        Assert.Contains("$filter=fields/Region%20eq%20'EMEA'", uri, StringComparison.Ordinal);
    }

    [Fact]
    public async Task GetItemsAsync_applies_fields_prefix_idempotently()
    {
        HttpRequestMessage? captured = null;
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                captured = request;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [] }""")
                };
            }));

        await client.GetItemsAsync(
            new GraphItemQueryOptions(Select: new[] { "fields/Title" }),
            CancellationToken.None);

        Assert.NotNull(captured);
        Assert.Contains("$select=fields/Title", captured!.RequestUri!.Query, StringComparison.Ordinal);
        Assert.DoesNotContain("fields/fields/", captured.RequestUri!.Query, StringComparison.Ordinal);
    }

    [Fact]
    public async Task GetItemsAsync_without_options_uses_expand_fields_only()
    {
        HttpRequestMessage? captured = null;
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                captured = request;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [] }""")
                };
            }));

        await client.GetItemsAsync(CancellationToken.None);

        Assert.NotNull(captured);
        Assert.Equal("?$expand=fields", captured!.RequestUri!.Query);
    }

    [Fact]
    public async Task GetItemsAsync_follows_nextLink_with_query_options()
    {
        var requests = new List<HttpRequestMessage>();
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                requests.Add(request);

                if (request.RequestUri!.Query.Contains("$skiptoken"))
                {
                    return new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = TestHelpers.CreateJsonContent("""
                        { "value": [ { "id": "2", "fields": { "Title": "Two" } } ] }
                        """)
                    };
                }

                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""
                    {
                      "@odata.nextLink": "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$skiptoken=page2",
                      "value": [ { "id": "1", "fields": { "Title": "One" } } ]
                    }
                    """)
                };
            }));

        var items = await client.GetItemsAsync(
            new GraphItemQueryOptions(Top: 1),
            CancellationToken.None);

        Assert.Equal(2, items.Count);
        Assert.Equal(2, requests.Count);
    }

    [Fact]
    public async Task Repository_GetAllAsync_overload_passes_query_to_client()
    {
        var services = new Microsoft.Extensions.DependencyInjection.ServiceCollection();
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
            }, isDefault: true);
        });

        using var provider = services.BuildServiceProvider();
        var mapper = provider.GetRequiredService<JamLabs.SharePoint.Lists.Mapping.SharePointEntityMapper>();
        var diagnostics = provider.GetRequiredService<JamLabs.SharePoint.Lists.Diagnostics.IDiagnosticsEmitter>();

        HttpRequestMessage? captured = null;
        var client = new GraphSharePointListClient(
            new HttpClient(new StubHttpMessageHandler(request =>
            {
                captured = request;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""
                    { "value": [ { "id": "1", "fields": { "ExternalId": "T-1", "Title": "One", "Region": "EMEA" } } ] }
                    """)
                };
            }))
            { BaseAddress = new Uri("https://graph.microsoft.com/v1.0/") },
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
            new RecordingMetricsEmitter());

        var repository = new JamLabs.SharePoint.Lists.Repositories.ConfiguredSharePointListRepository<CustomerRecord>(
            "org-a",
            "list-a",
            client,
            mapper,
            diagnostics,
            Microsoft.Extensions.Logging.Abstractions.NullLogger<JamLabs.SharePoint.Lists.Repositories.ConfiguredSharePointListRepository<CustomerRecord>>.Instance);

        var items = await repository.GetAllAsync(
            new GraphItemQueryOptions(Top: 10, Filter: "fields/Region eq 'EMEA'"),
            CancellationToken.None);

        Assert.Single(items);
        Assert.NotNull(captured);
        Assert.Contains("$top=10", captured!.RequestUri!.Query, StringComparison.Ordinal);
        Assert.Contains("$filter=fields/Region%20eq%20'EMEA'", captured.RequestUri!.Query, StringComparison.Ordinal);
    }
}