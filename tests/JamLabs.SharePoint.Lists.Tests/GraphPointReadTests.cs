using System.Net;
using System.Threading;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Mapping;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class GraphPointReadTests
{
    [Fact]
    public async Task GetItemAsync_returns_item_with_etag()
    {
        HttpRequestMessage? captured = null;
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                captured = request;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""
                    {
                      "id": "42",
                      "eTag": "\"etag-42\"",
                      "lastModifiedDateTime": "2026-12-16T00:00:00Z",
                      "fields": {
                        "ExternalId": "TICKET-42",
                        "Title": "Printer broken"
                      }
                    }
                    """)
                };
            }));

        var item = await client.GetItemAsync("42", CancellationToken.None);

        Assert.Equal("42", item.ItemId);
        Assert.Equal("\"etag-42\"", item.ETag);
        Assert.Equal("TICKET-42", item.Fields["ExternalId"]?.ToString());
        Assert.NotNull(captured);
        Assert.Contains("items/42", captured!.RequestUri!.AbsolutePath, StringComparison.Ordinal);
        Assert.Contains("$expand=fields", captured.RequestUri!.Query, StringComparison.Ordinal);
    }

    [Fact]
    public async Task GetItemAsync_maps_404_to_typed_not_found_naming_the_item()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.NotFound)));

        // §c2 parity: a point-read 404 is a typed GraphItemNotFoundException (an HttpRequestException
        // subclass), so base-type catches keep working and consumers can discriminate it.
        var ex = await Assert.ThrowsAsync<GraphItemNotFoundException>(
            () => client.GetItemAsync("missing-item", CancellationToken.None));

        Assert.Contains("missing-item", ex.Message, StringComparison.Ordinal);
        Assert.Equal("missing-item", ex.ItemId);
    }

    [Fact]
    public async Task GetItemAsync_rejects_blank_item_id()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.OK)));

        await Assert.ThrowsAsync<ArgumentException>(
            () => client.GetItemAsync("  ", CancellationToken.None));
    }

    [Fact]
    public async Task Repository_GetItemAsync_round_trips_etag_into_if_match_on_upsert()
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
        var mapper = provider.GetRequiredService<SharePointEntityMapper>();
        var diagnostics = provider.GetRequiredService<JamLabs.SharePoint.Lists.Diagnostics.IDiagnosticsEmitter>();

        var requests = new List<HttpRequestMessage>();
        var getCounter = 0;
        var handler = new StubHttpMessageHandler(request =>
        {
            requests.Add(request);
            if (request.Method == HttpMethod.Get)
            {
                // first GET is the point read; later GETs are the post-PATCH re-read
                var isFirstRead = Interlocked.Increment(ref getCounter) == 1;
                var json = isFirstRead
                    ? """
                      {
                        "id": "7",
                        "eTag": "\"etag-7\"",
                        "lastModifiedDateTime": "2026-12-16T00:00:00Z",
                        "fields": { "ExternalId": "TICKET-7", "Title": "Old title" }
                      }
                      """
                    : """
                      {
                        "id": "7",
                        "eTag": "\"etag-8\"",
                        "lastModifiedDateTime": "2026-12-16T01:00:00Z",
                        "fields": { "ExternalId": "TICKET-7", "Title": "New title" }
                      }
                      """;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent(json)
                };
            }

            // PATCH response body
            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""
                {
                  "id": "7",
                  "eTag": "\"etag-8\"",
                  "lastModifiedDateTime": "2026-12-16T01:00:00Z",
                  "fields": { "ExternalId": "TICKET-7", "Title": "New title" }
                }
                """)
            };
        });

        var client = new GraphSharePointListClient(
            new HttpClient(handler) { BaseAddress = new Uri("https://graph.microsoft.com/v1.0/") },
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

        var repository = new ConfiguredSharePointListRepository<CustomerRecord>(
            "org-a",
            "list-a",
            client,
            mapper,
            diagnostics,
            Microsoft.Extensions.Logging.Abstractions.NullLogger<ConfiguredSharePointListRepository<CustomerRecord>>.Instance);

        var item = await repository.GetItemAsync("7", CancellationToken.None);
        Assert.Equal("\"etag-7\"", item.ETag);

        item.Name = "New title";
        var stored = await repository.UpsertAsync(item, CancellationToken.None);

        Assert.Equal("\"etag-8\"", stored.ETag);
        var upsert = Assert.Single(requests, request => request.Method == HttpMethod.Patch);
        Assert.True(upsert.Headers.Contains("If-Match"));
        Assert.Equal("etag-7", upsert.Headers.GetValues("If-Match").Single().Trim('"'));
    }
}
