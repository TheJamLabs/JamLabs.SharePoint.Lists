using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using JamLabs.SharePoint.Lists.Coordination;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Coordination;

public sealed class GraphDistributedLockProvider : IDistributedLockProvider
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IGraphAccessTokenProviderFactory _tokenProviderFactory;
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly GraphDistributedLockProviderOptions _options;

    public GraphDistributedLockProvider(
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphAccessTokenProviderFactory tokenProviderFactory,
        IHttpClientFactory httpClientFactory,
        GraphDistributedLockProviderOptions options)
    {
        _configurationRegistry = configurationRegistry;
        _tokenProviderFactory = tokenProviderFactory;
        _httpClientFactory = httpClientFactory;
        _options = options;
    }

    public async Task<IDistributedLockHandle> AcquireAsync(
        DistributedLockRequest request,
        CancellationToken cancellationToken)
    {
        var options = _configurationRegistry.Get(request.OrganizationKey);
        var token = await _tokenProviderFactory.Create(request.OrganizationKey)
            .GetAccessTokenAsync(cancellationToken)
            .ConfigureAwait(false);
        var ownerId = $"{Environment.MachineName}:{Environment.ProcessId}:{Guid.NewGuid():N}";
        var lockListId = await ResolveLockListIdAsync(options, token, cancellationToken).ConfigureAwait(false);
        var lockKey = $"{request.OrganizationKey}|{request.ListScope}|{request.OperationName}";
        var deadline = DateTimeOffset.UtcNow + request.AcquireTimeout;

        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var held = await FindActiveLockAsync(options, token, lockListId, lockKey, cancellationToken).ConfigureAwait(false);
            if (held.itemId is null)
            {
                var created = await TryCreateLockAsync(options, token, lockListId, lockKey, ownerId, cancellationToken).ConfigureAwait(false);
                if (created.itemId is not null)
                {
                    // Graph list-item creates are not atomic, so re-validate: the earliest unexpired
                    // row is authoritative and a concurrent creator can race the same create window.
                    var winner = await FindActiveLockAsync(options, token, lockListId, lockKey, cancellationToken).ConfigureAwait(false);
                    if (string.Equals(winner.itemId, created.itemId, StringComparison.Ordinal))
                    {
                        return new DistributedLockHandle(
                            DistributedLockOutcome.Acquired,
                            ownerId,
                            releaseAsync: () => ReleaseAsync(options, token, lockListId, created.itemId, cancellationToken));
                    }
                }
            }

            if (DateTimeOffset.UtcNow >= deadline)
            {
                return new DistributedLockHandle(
                    DistributedLockOutcome.TimedOut,
                    ownerId,
                    "Graph lock acquisition timed out.");
            }

            await Task.Delay(request.RetryInterval, cancellationToken).ConfigureAwait(false);
        }
    }

    private async Task<string> ResolveLockListIdAsync(
        SharePointListOptions options,
        string token,
        CancellationToken cancellationToken)
    {
        // Escape single quotes so a lock-list name containing an apostrophe cannot break the OData $filter.
        var escapedFilterName = _options.LockListName.Replace("'", "''");
        using var response = await SendAsync(
            options,
            HttpMethod.Get,
            $"sites/{Uri.EscapeDataString(options.SiteId)}/lists?$filter=displayName eq '{escapedFilterName}'",
            token,
            null,
            cancellationToken).ConfigureAwait(false);
        response.EnsureSuccessStatusCode();
        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
        using var document = await JsonDocument.ParseAsync(stream, cancellationToken: cancellationToken).ConfigureAwait(false);
        var listElement = document.RootElement.GetProperty("value").EnumerateArray().FirstOrDefault();
        if (listElement.ValueKind == JsonValueKind.Object && listElement.TryGetProperty("id", out var id))
        {
            return id.GetString() ?? throw new InvalidOperationException("Lock list id was null.");
        }

        try
        {
            using var createResponse = await SendAsync(
                options,
                HttpMethod.Post,
                $"sites/{Uri.EscapeDataString(options.SiteId)}/lists",
                token,
                JsonSerializer.Serialize(new
                {
                    displayName = _options.LockListName,
                    list = new { template = "genericList" },
                }),
                cancellationToken).ConfigureAwait(false);
            createResponse.EnsureSuccessStatusCode();
            await using var createStream = await createResponse.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
            using var createDocument = await JsonDocument.ParseAsync(createStream, cancellationToken: cancellationToken).ConfigureAwait(false);
            return createDocument.RootElement.GetProperty("id").GetString()
                   ?? throw new InvalidOperationException("Lock list creation did not return an id.");
        }
        catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.Conflict)
        {
            // A concurrent request created the list between the check and the create; re-resolve it.
            return await ResolveLockListIdAsync(options, token, cancellationToken).ConfigureAwait(false);
        }
    }

    private async Task<(string? itemId, DateTimeOffset? expiresAt, string? ownerId)> FindActiveLockAsync(
        SharePointListOptions options,
        string token,
        string lockListId,
        string lockKey,
        CancellationToken cancellationToken)
    {
        // Escape single quotes so a lock key containing an apostrophe cannot break the OData $filter.
        var escapedLockKey = lockKey.Replace("'", "''");
        using var response = await SendAsync(
            options,
            HttpMethod.Get,
            $"sites/{Uri.EscapeDataString(options.SiteId)}/lists/{Uri.EscapeDataString(lockListId)}/items?$filter=Title eq '{escapedLockKey}'&$expand=fields($select=Title,JamLabsOwnerId,{_options.ExpiresAtFieldName})",
            token,
            null,
            cancellationToken).ConfigureAwait(false);
        response.EnsureSuccessStatusCode();
        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
        using var document = await JsonDocument.ParseAsync(stream, cancellationToken: cancellationToken).ConfigureAwait(false);

        var now = DateTimeOffset.UtcNow;
        string? bestItemId = null;
        DateTimeOffset? bestExpiresAt = null;
        string? bestOwnerId = null;
        foreach (var item in document.RootElement.GetProperty("value").EnumerateArray())
        {
            if (!item.TryGetProperty("fields", out var fields) ||
                !item.TryGetProperty("id", out var id))
            {
                continue;
            }

            var expiresAt = GetDateTimeOffset(fields, _options.ExpiresAtFieldName);
            if (expiresAt is null || expiresAt <= now)
            {
                // Remove expired leases while scanning so the lock list does not grow without bound.
                await CleanupExpiredItemAsync(options, token, lockListId, id.GetString(), cancellationToken).ConfigureAwait(false);
                continue;
            }

            var itemId = id.GetString();
            var activeOwnerId = fields.TryGetProperty("JamLabsOwnerId", out var owner)
                ? owner.GetString()
                : null;

            // Among unexpired rows the earliest lease wins, so concurrent creators cannot both hold.
            if (bestExpiresAt is null
                || expiresAt < bestExpiresAt.Value
                || (expiresAt == bestExpiresAt.Value && itemId is not null && string.CompareOrdinal(itemId, bestItemId) < 0))
            {
                bestItemId = itemId;
                bestExpiresAt = expiresAt;
                bestOwnerId = activeOwnerId;
            }
        }

        return (bestItemId, bestExpiresAt, bestOwnerId);
    }

    private async Task CleanupExpiredItemAsync(
        SharePointListOptions options,
        string token,
        string lockListId,
        string? itemId,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(itemId))
        {
            return;
        }

        try
        {
            using var response = await SendAsync(
                options,
                HttpMethod.Delete,
                $"sites/{Uri.EscapeDataString(options.SiteId)}/lists/{Uri.EscapeDataString(lockListId)}/items/{Uri.EscapeDataString(itemId)}",
                token,
                null,
                cancellationToken).ConfigureAwait(false);
            if (!response.IsSuccessStatusCode && response.StatusCode != HttpStatusCode.NotFound)
            {
                response.EnsureSuccessStatusCode();
            }
        }
        catch (Exception)
        {
            // Best-effort cleanup only; a stale item that cannot be removed must not fail acquisition.
        }
    }

    private async Task<(string? itemId, HttpStatusCode statusCode)> TryCreateLockAsync(
        SharePointListOptions options,
        string token,
        string lockListId,
        string lockKey,
        string ownerId,
        CancellationToken cancellationToken)
    {
        var expiresAt = DateTimeOffset.UtcNow + _options.LeaseDuration;
        using var response = await SendAsync(
            options,
            HttpMethod.Post,
            $"sites/{Uri.EscapeDataString(options.SiteId)}/lists/{Uri.EscapeDataString(lockListId)}/items",
            token,
            JsonSerializer.Serialize(new
            {
                fields = new Dictionary<string, object?>
                {
                    ["Title"] = lockKey,
                    ["JamLabsOwnerId"] = ownerId,
                    [_options.ExpiresAtFieldName] = expiresAt.UtcDateTime.ToString("O"),
                },
            }),
            cancellationToken).ConfigureAwait(false);

        if (!response.IsSuccessStatusCode)
        {
            return (null, response.StatusCode);
        }

        await using var stream = await response.Content.ReadAsStreamAsync(cancellationToken).ConfigureAwait(false);
        using var document = await JsonDocument.ParseAsync(stream, cancellationToken: cancellationToken).ConfigureAwait(false);
        return (document.RootElement.GetProperty("id").GetString(), response.StatusCode);
    }

    private async ValueTask ReleaseAsync(
        SharePointListOptions options,
        string token,
        string lockListId,
        string itemId,
        CancellationToken cancellationToken)
    {
        using var response = await SendAsync(
            options,
            HttpMethod.Delete,
            $"sites/{Uri.EscapeDataString(options.SiteId)}/lists/{Uri.EscapeDataString(lockListId)}/items/{Uri.EscapeDataString(itemId)}",
            token,
            null,
            cancellationToken).ConfigureAwait(false);

        if (!response.IsSuccessStatusCode && response.StatusCode != HttpStatusCode.NotFound)
        {
            response.EnsureSuccessStatusCode();
        }
    }

    private async Task<HttpResponseMessage> SendAsync(
        SharePointListOptions options,
        HttpMethod method,
        string uri,
        string token,
        string? jsonPayload,
        CancellationToken cancellationToken)
    {
        var client = _httpClientFactory.CreateClient("JamLabs.SharePoint.Lists.Graph");
        using var request = new HttpRequestMessage(method, BuildRequestUri(uri, options.BaseUrl));
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", token);
        if (jsonPayload is not null)
        {
            request.Content = new StringContent(jsonPayload, Encoding.UTF8, "application/json");
        }

        return await client.SendAsync(request, cancellationToken).ConfigureAwait(false);
    }

    internal static Uri BuildRequestUri(string requestUri, string baseUrl)
    {
        if (Uri.TryCreate(requestUri, UriKind.Absolute, out var absoluteUri))
        {
            return absoluteUri;
        }

        return new Uri(new Uri(baseUrl.TrimEnd('/') + "/"), requestUri.TrimStart('/'));
    }

    private static DateTimeOffset? GetDateTimeOffset(JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var value) || value.ValueKind != JsonValueKind.String)
        {
            return null;
        }

        return DateTimeOffset.TryParse(value.GetString(), out var parsed)
            ? parsed
            : null;
    }
}
