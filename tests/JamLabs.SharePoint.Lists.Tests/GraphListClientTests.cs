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

public sealed class GraphListClientTests
{
    [Fact]
    public async Task GraphListClient_returns_items_from_single_page_response()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""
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
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                requests.Add(request);

                if (request.RequestUri!.AbsoluteUri == "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$expand=fields")
                {
                    return new HttpResponseMessage(HttpStatusCode.OK)
                    {
                        Content = TestHelpers.CreateJsonContent("""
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
                    Content = TestHelpers.CreateJsonContent("""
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
            Content = TestHelpers.CreateJsonContent("""{ "value": [] }"""),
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
}
