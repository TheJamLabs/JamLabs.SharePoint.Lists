using System.Net;
using System.Net.Http.Headers;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Policies;

namespace JamLabs.SharePoint.Lists.Tests;

/// <summary>
/// The Helpdesk §c2 wire-contract parity tests (ADR-0008 adoption): pagination cursor, Prefer
/// header, $top clamp, typed 429/412/404 errors, the handler test seam, and the §5 query gates.
/// </summary>
public sealed class HelpdeskWireContractTests
{
    [Fact]
    public async Task ReadPageAsync_returns_nextLink_verbatim_as_cursor_without_following_it()
    {
        var requests = new List<HttpRequestMessage>();
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                requests.Add(request);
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

        var page = await client.ReadPageAsync(
            new GraphItemQueryOptions(Top: 1, FollowAllPages: false),
            CancellationToken.None);

        Assert.Single(page.Items);
        Assert.Equal(
            "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$skiptoken=page2",
            page.NextContinuationToken);
        Assert.Single(requests); // the cursor was NOT followed
    }

    [Fact]
    public async Task ReadPageAsync_honours_continuation_token_verbatim_as_first_request()
    {
        HttpRequestMessage? captured = null;
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(request =>
            {
                captured = request;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "2", "fields": { "Title": "Two" } } ] }""")
                };
            }));

        var page = await client.ReadPageAsync(
            new GraphItemQueryOptions(
                ContinuationToken: "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$skiptoken=resume-here",
                FollowAllPages: false),
            CancellationToken.None);

        Assert.NotNull(captured);
        Assert.Equal(
            "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$skiptoken=resume-here",
            captured!.RequestUri!.AbsoluteUri);
        Assert.Single(page.Items);
        Assert.Null(page.NextContinuationToken);
    }

    [Fact]
    public async Task ReadPageAsync_returns_null_cursor_on_last_page()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ =>
                new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "9", "fields": {} } ] }""")
                }));

        var page = await client.ReadPageAsync(
            new GraphItemQueryOptions(FollowAllPages: false),
            CancellationToken.None);

        Assert.Single(page.Items);
        Assert.Null(page.NextContinuationToken);
    }

    [Fact]
    public async Task GetItemsAsync_still_follows_nextLink_to_completion_by_default()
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
                        Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "2", "fields": {} } ] }""")
                    };
                }

                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""
                    {
                      "@odata.nextLink": "https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items?$skiptoken=page2",
                      "value": [ { "id": "1", "fields": {} } ]
                    }
                    """)
                };
            }));

        var items = await client.GetItemsAsync(new GraphItemQueryOptions(Top: 1), CancellationToken.None);

        Assert.Equal(2, items.Count);
        Assert.Equal(2, requests.Count);
    }

    [Fact]
    public async Task GetItemsAsync_sends_prefer_paginate_header_on_reads()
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
        Assert.True(captured!.Headers.TryGetValues("Prefer", out var values));
        Assert.Equal("paginate", Assert.Single(values!));
    }

    [Fact]
    public async Task GetItemsAsync_clamps_top_to_200()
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

        await client.GetItemsAsync(new GraphItemQueryOptions(Top: 5000), CancellationToken.None);

        Assert.NotNull(captured);
        Assert.Contains("$top=200", captured!.RequestUri!.Query, StringComparison.Ordinal);
    }

    [Fact]
    public async Task GetItemsAsync_throws_typed_throttled_exception_with_retry_after()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ =>
            {
                var response = new HttpResponseMessage(HttpStatusCode.TooManyRequests);
                response.Headers.TryAddWithoutValidation("Retry-After", "7");
                return response;
            }));

        var ex = await Assert.ThrowsAsync<GraphThrottledException>(
            () => client.GetItemsAsync(CancellationToken.None));

        Assert.Equal(7, ex.RetryAfterSeconds);
        Assert.IsAssignableFrom<HttpRequestException>(ex);
    }

    [Fact]
    public async Task GetItemsAsync_throttled_exception_retry_after_is_zero_when_unparseable()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.TooManyRequests)));

        var ex = await Assert.ThrowsAsync<GraphThrottledException>(
            () => client.GetItemsAsync(CancellationToken.None));

        Assert.Equal(0, ex.RetryAfterSeconds);
    }

    [Fact]
    public async Task UpsertAsync_maps_412_to_typed_conflict_exception()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.PreconditionFailed)));

        var item = new SharePointListItemDocument("42", "\"etag-1\"", null, new Dictionary<string, object?>());

        var ex = await Assert.ThrowsAsync<GraphConflictException>(
            () => client.UpsertAsync(item, CancellationToken.None));

        Assert.Equal("42", ex.ItemId);
        Assert.IsAssignableFrom<HttpRequestException>(ex);
    }

    [Fact]
    public async Task GetItemAsync_maps_404_to_typed_item_not_found_exception()
    {
        var client = TestHelpers.CreateGraphListClient(
            new StubGraphAccessTokenProvider(),
            new StubHttpMessageHandler(_ => new HttpResponseMessage(HttpStatusCode.NotFound)));

        var ex = await Assert.ThrowsAsync<GraphItemNotFoundException>(
            () => client.GetItemAsync("missing-item", CancellationToken.None));

        Assert.Equal("missing-item", ex.ItemId);
        Assert.Contains("missing-item", ex.Message, StringComparison.Ordinal);
        Assert.IsAssignableFrom<HttpRequestException>(ex);
    }

    [Fact]
    public async Task GraphSharePointListClient_uses_injected_handler_override()
    {
        HttpRequestMessage? captured = null;
        var httpClient = new HttpClient(new StubHttpMessageHandler(_ =>
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [] }""")
            }))
        {
            BaseAddress = new Uri("https://graph.microsoft.com/v1.0/"),
        };

        var client = new GraphSharePointListClient(
            httpClient,
            new JamLabs.SharePoint.Lists.Options.SharePointListOptions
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
            new RecordingMetricsEmitter(),
            new StubHttpMessageHandler(request =>
            {
                captured = request;
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "7", "fields": {} } ] }""")
                };
            }));

        var items = await client.GetItemsAsync(CancellationToken.None);

        Assert.NotNull(captured);
        Assert.Single(items);
        Assert.Equal("7", items[0].ItemId);
    }

    [Fact]
    public void StandardQueryGates_field_belongs_refuses_off_map_column()
    {
        var gates = new StandardQueryGates();
        var columns = new[] { "Title", "Ref" };

        var ex = Assert.Throws<QueryGateViolationException>(() =>
            gates.CheckFieldBelongs(
                "IT-Tickets",
                columns,
                [new QueryFilterClause("AssignedTo", QueryFilterOp.Equal, "x")],
                []));

        Assert.Contains("AssignedTo", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void StandardQueryGates_choice_filter_refuses_unstored_name()
    {
        var gates = new StandardQueryGates();
        var choiceColumns = new Dictionary<string, IReadOnlyList<string>>
        {
            ["StateValue"] = ["New", "Open", "Closed"],
        };

        var ex = Assert.Throws<QueryGateViolationException>(() =>
            gates.CheckChoiceValues(
                "IT-Tickets",
                choiceColumns,
                [new QueryFilterClause("StateValue", QueryFilterOp.In, "Open;Exploded")]));

        Assert.Contains("Exploded", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void StandardQueryGates_growing_list_refuses_unbounded_sweep()
    {
        var gates = new StandardQueryGates();

        var ex = Assert.Throws<QueryGateViolationException>(() =>
            gates.CheckBounded(
                "IT-Tickets",
                growing: true,
                archiveBucketColumn: "ArchiveBucket",
                indexedTimestampColumns: ["FirstResponseAt"],
                [new QueryFilterClause("Title", QueryFilterOp.Equal, "x")]));

        Assert.Contains("N-05", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public void StandardQueryGates_growing_list_accepts_archive_bucket_predicate()
    {
        var gates = new StandardQueryGates();

        gates.CheckBounded(
            "IT-Tickets",
            growing: true,
            archiveBucketColumn: "ArchiveBucket",
            indexedTimestampColumns: ["FirstResponseAt"],
            [new QueryFilterClause("ArchiveBucket", QueryFilterOp.Equal, "2026")]);
    }

    [Fact]
    public void StandardQueryGates_growing_list_accepts_indexed_timestamp_range()
    {
        var gates = new StandardQueryGates();

        gates.CheckBounded(
            "IT-Tickets",
            growing: true,
            archiveBucketColumn: "ArchiveBucket",
            indexedTimestampColumns: ["FirstResponseAt"],
            [new QueryFilterClause("FirstResponseAt", QueryFilterOp.GreaterThan, "2026-01-01T00:00:00Z")]);
    }
}
