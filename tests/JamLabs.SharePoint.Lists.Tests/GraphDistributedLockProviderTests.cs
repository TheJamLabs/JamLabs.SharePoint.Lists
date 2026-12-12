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

public sealed class GraphDistributedLockProviderTests
{
    [Fact]
    public async Task GraphDistributedLockProvider_acquires_free_scope_and_releases()
    {
        var future = DateTimeOffset.UtcNow.AddMinutes(5).ToString("O");
        var responses = new Queue<HttpResponseMessage>(new HttpResponseMessage[]
        {
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "lock-list" } ] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.Created)
            {
                Content = TestHelpers.CreateJsonContent("""{ "id": "lock-item" }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent(
                    $$"""{ "value": [ { "id": "lock-item", "fields": { "Title": "org-a|RiskRegister|provisioning.reconcile", "JamLabsOwnerId": "owner-1", "JamLabsExpiresAtUtc": "{{future}}" } } ] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.NoContent),
        });
        var requests = new List<HttpRequestMessage>();
        Task<string>? createBodyTask = null;
        var provider = TestHelpers.CreateGraphLockProvider(new StubHttpMessageHandler(request =>
        {
            requests.Add(request);
            if (request.Method == HttpMethod.Post)
            {
                createBodyTask = request.Content!.ReadAsStringAsync();
            }

            return responses.Dequeue();
        }));

        var handle = await provider.AcquireAsync(
            new DistributedLockRequest("org-a", "RiskRegister", "provisioning.reconcile", TimeSpan.FromSeconds(5), TimeSpan.FromMilliseconds(10)),
            CancellationToken.None);

        await handle.DisposeAsync();

        Assert.Equal(DistributedLockOutcome.Acquired, handle.Outcome);
        Assert.NotNull(handle.OwnerId);
        Assert.Equal(5, requests.Count);
        Assert.Equal(
            new[] { HttpMethod.Get, HttpMethod.Get, HttpMethod.Post, HttpMethod.Get, HttpMethod.Delete },
            requests.Select(request => request.Method).ToArray());
        Assert.All(
            requests,
            request => Assert.StartsWith("https://graph.microsoft.com/v1.0/sites/", request.RequestUri!.AbsoluteUri, StringComparison.Ordinal));
        Assert.All(requests, request => Assert.Equal("Bearer", request.Headers.Authorization?.Scheme));
        Assert.Contains("/lists/lock-list/items/lock-item", requests[4].RequestUri!.AbsoluteUri, StringComparison.Ordinal);
        var createBody = await createBodyTask!;
        Assert.Contains("org-a|RiskRegister|provisioning.reconcile", createBody, StringComparison.Ordinal);
    }

    [Fact]
    public async Task GraphDistributedLockProvider_retries_until_scope_is_free()
    {
        var future = DateTimeOffset.UtcNow.AddMinutes(5).ToString("O");
        var activeLease =
            $$"""{ "value": [ { "id": "other-item", "fields": { "Title": "org-a|RiskRegister|provisioning.reconcile", "JamLabsOwnerId": "owner-2", "JamLabsExpiresAtUtc": "{{future}}" } } ] }""";
        var responses = new Queue<HttpResponseMessage>(new HttpResponseMessage[]
        {
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "lock-list" } ] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK) { Content = TestHelpers.CreateJsonContent(activeLease) },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.Created)
            {
                Content = TestHelpers.CreateJsonContent("""{ "id": "lock-item" }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent(
                    $$"""{ "value": [ { "id": "lock-item", "fields": { "Title": "org-a|RiskRegister|provisioning.reconcile", "JamLabsOwnerId": "owner-1", "JamLabsExpiresAtUtc": "{{future}}" } } ] }"""),
            },
        });
        var requests = new List<HttpRequestMessage>();
        var provider = TestHelpers.CreateGraphLockProvider(new StubHttpMessageHandler(request =>
        {
            requests.Add(request);
            return responses.Dequeue();
        }));

        var handle = await provider.AcquireAsync(
            new DistributedLockRequest("org-a", "RiskRegister", "provisioning.reconcile", TimeSpan.FromSeconds(5), TimeSpan.FromMilliseconds(10)),
            CancellationToken.None);

        Assert.Equal(DistributedLockOutcome.Acquired, handle.Outcome);
        Assert.Equal(5, requests.Count);
        Assert.Contains("/items", requests[1].RequestUri!.AbsoluteUri, StringComparison.Ordinal);
        _ = handle;
    }

    [Fact]
    public async Task GraphDistributedLockProvider_times_out_when_scope_stays_locked()
    {
        var future = DateTimeOffset.UtcNow.AddMinutes(5).ToString("O");
        var provider = TestHelpers.CreateGraphLockProvider(new StubHttpMessageHandler(request =>
        {
            var path = request.RequestUri!.AbsoluteUri;
            if (path.Contains("?$filter=displayName", StringComparison.Ordinal))
            {
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "lock-list" } ] }"""),
                };
            }

            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent(
                    $$"""{ "value": [ { "id": "other-item", "fields": { "Title": "org-a|RiskRegister|provisioning.reconcile", "JamLabsOwnerId": "owner-2", "JamLabsExpiresAtUtc": "{{future}}" } } ] }"""),
            };
        }));

        var handle = await provider.AcquireAsync(
            new DistributedLockRequest("org-a", "RiskRegister", "provisioning.reconcile", TimeSpan.FromMilliseconds(30), TimeSpan.FromMilliseconds(10)),
            CancellationToken.None);

        Assert.Equal(DistributedLockOutcome.TimedOut, handle.Outcome);
        Assert.Equal("Graph lock acquisition timed out.", handle.Message);
        _ = handle;
    }

    [Fact]
    public async Task GraphDistributedLockProvider_cleans_up_expired_lease_and_tolerates_not_found()
    {
        var past = DateTimeOffset.UtcNow.AddMinutes(-5).ToString("O");
        var future = DateTimeOffset.UtcNow.AddMinutes(5).ToString("O");
        var requests = new List<HttpRequestMessage>();
        var provider = TestHelpers.CreateGraphLockProvider(new StubHttpMessageHandler(request =>
        {
            requests.Add(request);
            var path = request.RequestUri!.AbsoluteUri;
            if (path.Contains("?$filter=displayName", StringComparison.Ordinal))
            {
                return new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "lock-list" } ] }"""),
                };
            }

            if (request.Method == HttpMethod.Delete)
            {
                return new HttpResponseMessage(HttpStatusCode.NotFound);
            }

            if (request.Method == HttpMethod.Post)
            {
                return new HttpResponseMessage(HttpStatusCode.Created)
                {
                    Content = TestHelpers.CreateJsonContent("""{ "id": "lock-item" }"""),
                };
            }

            // First items read holds an expired lease; the re-validation read returns our row.
            var itemsReads = requests.Count(request => request.Method == HttpMethod.Get && request.RequestUri!.AbsoluteUri.Contains("/items", StringComparison.Ordinal));
            return itemsReads == 1
                ? new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent(
                        $$"""{ "value": [ { "id": "stale-item", "fields": { "Title": "org-a|RiskRegister|provisioning.reconcile", "JamLabsOwnerId": "owner-2", "JamLabsExpiresAtUtc": "{{past}}" } } ] }"""),
                }
                : new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent(
                        $$"""{ "value": [ { "id": "lock-item", "fields": { "Title": "org-a|RiskRegister|provisioning.reconcile", "JamLabsOwnerId": "owner-1", "JamLabsExpiresAtUtc": "{{future}}" } } ] }"""),
                };
        }));

        var handle = await provider.AcquireAsync(
            new DistributedLockRequest("org-a", "RiskRegister", "provisioning.reconcile", TimeSpan.FromSeconds(5), TimeSpan.FromMilliseconds(10)),
            CancellationToken.None);

        Assert.Equal(DistributedLockOutcome.Acquired, handle.Outcome);
        Assert.Contains(
            requests,
            request => request.Method == HttpMethod.Delete
                && request.RequestUri!.AbsoluteUri.Contains("/items/stale-item", StringComparison.Ordinal));
        _ = handle;
    }

    [Fact]
    public async Task GraphDistributedLockProvider_recovers_when_list_creation_conflicts()
    {
        var future = DateTimeOffset.UtcNow.AddMinutes(5).ToString("O");
        var responses = new Queue<HttpResponseMessage>(new HttpResponseMessage[]
        {
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.Conflict),
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "lock-list" } ] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.Created)
            {
                Content = TestHelpers.CreateJsonContent("""{ "id": "lock-item" }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent(
                    $$"""{ "value": [ { "id": "lock-item", "fields": { "Title": "org-a|RiskRegister|provisioning.reconcile", "JamLabsOwnerId": "owner-1", "JamLabsExpiresAtUtc": "{{future}}" } } ] }"""),
            },
        });
        var requests = new List<HttpRequestMessage>();
        var provider = TestHelpers.CreateGraphLockProvider(new StubHttpMessageHandler(request =>
        {
            requests.Add(request);
            return responses.Dequeue();
        }));

        var handle = await provider.AcquireAsync(
            new DistributedLockRequest("org-a", "RiskRegister", "provisioning.reconcile", TimeSpan.FromSeconds(5), TimeSpan.FromMilliseconds(10)),
            CancellationToken.None);

        Assert.Equal(DistributedLockOutcome.Acquired, handle.Outcome);
        Assert.Equal(6, requests.Count);
        Assert.Equal(HttpMethod.Post, requests[1].Method);
        Assert.EndsWith("/lists", requests[1].RequestUri!.AbsoluteUri, StringComparison.Ordinal);
        Assert.Equal(HttpMethod.Get, requests[2].Method);
        _ = handle;
    }

    [Fact]
    public async Task GraphDistributedLockProvider_escapes_apostrophes_in_odata_filter()
    {
        var future = DateTimeOffset.UtcNow.AddMinutes(5).ToString("O");
        var responses = new Queue<HttpResponseMessage>(new HttpResponseMessage[]
        {
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [ { "id": "lock-list" } ] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{ "value": [] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.Created)
            {
                Content = TestHelpers.CreateJsonContent("""{ "id": "lock-item" }"""),
            },
            new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent(
                    $$"""{ "value": [ { "id": "lock-item", "fields": { "Title": "org-a|RiskRegister|o'clock", "JamLabsOwnerId": "owner-1", "JamLabsExpiresAtUtc": "{{future}}" } } ] }"""),
            },
            new HttpResponseMessage(HttpStatusCode.NoContent),
        });
        var requests = new List<HttpRequestMessage>();
        var provider = TestHelpers.CreateGraphLockProvider(new StubHttpMessageHandler(request =>
        {
            requests.Add(request);
            return responses.Dequeue();
        }));

        var handle = await provider.AcquireAsync(
            new DistributedLockRequest("org-a", "RiskRegister", "o'clock", TimeSpan.FromSeconds(5), TimeSpan.FromMilliseconds(10)),
            CancellationToken.None);

        Assert.Equal(DistributedLockOutcome.Acquired, handle.Outcome);
        Assert.Contains(
            requests,
            request => request.RequestUri!.AbsoluteUri.Contains("Title%20eq%20'org-a%7CRiskRegister%7Co''clock'", StringComparison.Ordinal));
        _ = handle;
    }
}
