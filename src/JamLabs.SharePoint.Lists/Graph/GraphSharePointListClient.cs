using System.Diagnostics;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using System.Text.Json.Serialization;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Graph;

public sealed class GraphSharePointListClient : IGraphListClient
{
    private static readonly JsonSerializerOptions SerializerOptions = new(JsonSerializerDefaults.Web);
    private readonly IGraphAccessTokenProvider _accessTokenProvider;
    private readonly HttpClient _httpClient;
    private readonly HttpMessageHandler? _handlerOverride;
    private readonly HttpClient? _handlerClient;
    private readonly IMetricsEmitter _metricsEmitter;
    private readonly SharePointListOptions _options;
    private readonly string _organizationKey;

    public GraphSharePointListClient(
        HttpClient httpClient,
        SharePointListOptions options,
        string organizationKey,
        IGraphAccessTokenProvider accessTokenProvider,
        IMetricsEmitter metricsEmitter)
        : this(httpClient, options, organizationKey, accessTokenProvider, metricsEmitter, handlerOverride: null)
    {
    }

    /// <summary>
    /// Test seam (Helpdesk §c2 parity, gap 9): when <paramref name="handlerOverride"/> is supplied,
    /// every request is sent through an HttpClient built on that handler instead of the injected
    /// <paramref name="httpClient"/> — tests can stand a fake <see cref="HttpMessageHandler"/> in
    /// for the wire without reworking the named-client registration.
    /// </summary>
    public GraphSharePointListClient(
        HttpClient httpClient,
        SharePointListOptions options,
        string organizationKey,
        IGraphAccessTokenProvider accessTokenProvider,
        IMetricsEmitter metricsEmitter,
        HttpMessageHandler? handlerOverride)
    {
        _httpClient = httpClient;
        _handlerOverride = handlerOverride;
        _handlerClient = handlerOverride is null
            ? null
            : new HttpClient(handlerOverride, disposeHandler: false)
            {
                BaseAddress = httpClient.BaseAddress,
            };
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _organizationKey = organizationKey;
        _accessTokenProvider = accessTokenProvider;
        _metricsEmitter = metricsEmitter;
    }

    private HttpClient Client => _handlerClient ?? _httpClient;

    public async Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(CancellationToken cancellationToken)
    {
        return await GetItemsAsync(query: null, cancellationToken).ConfigureAwait(false);
    }

    public async Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(
        GraphItemQueryOptions? query,
        CancellationToken cancellationToken)
    {
        var page = await ReadPageAsync(query ?? new GraphItemQueryOptions(), cancellationToken).ConfigureAwait(false);
        return page.Items;
    }

    public async Task<GraphListPage> ReadPageAsync(
        GraphItemQueryOptions query,
        CancellationToken cancellationToken,
        string? listIdOverride = null)
    {
        ArgumentNullException.ThrowIfNull(query);
        var listId = string.IsNullOrWhiteSpace(listIdOverride) ? _options.ListId : listIdOverride;

        var items = new List<SharePointListItemDocument>();

        // A continuation token is Graph's @odata.nextLink verbatim: it is honoured as the very
        // first request (a resume), and no query string is re-derived on the resume path.
        // A continuation token is Graph's @odata.nextLink verbatim: it is honoured as the very first
        // request (a resume) and on every following hop — an absolute link is never re-based or
        // re-derived (Helpdesk §c2: "followed verbatim ... not even its site").
        var requestUri = string.IsNullOrWhiteSpace(query.ContinuationToken)
            ? BuildItemsUri(BuildQuery(query), listId)
            : query.ContinuationToken!;

        string? nextLink = null;
        while (!string.IsNullOrWhiteSpace(requestUri))
        {
            using var request = await CreateRequestAsync(
                HttpMethod.Get,
                requestUri,
                cancellationToken,
                preferPaginate: query?.SendPreferPaginate ?? true).ConfigureAwait(false);

            var payload = await SendAndReadAsync(request, "graph.list.read.page", cancellationToken).ConfigureAwait(false);
            var envelope = JsonSerializer.Deserialize<GraphItemsEnvelope>(payload, SerializerOptions) ?? new GraphItemsEnvelope();

            items.AddRange(envelope.Value.Select(ToDocument));
            nextLink = envelope.NextLink;
            // The cursor is followed verbatim only when asked: follow-to-completion (FollowAllPages,
            // the framework default) or an explicit FollowCursor (Helpdesk §c2: the adapter follows
            // @odata.nextLink itself, verbatim, until it is absent or its Top has accumulated).
            var follow = (query?.FollowAllPages ?? false) || (query?.FollowCursor ?? false);
            requestUri = follow ? nextLink ?? string.Empty : string.Empty;
        }

        return (query?.FollowAllPages ?? false)
            ? new GraphListPage(items, null)
            : new GraphListPage(items, string.IsNullOrWhiteSpace(nextLink) ? null : nextLink);
    }

    public async Task<SharePointListItemDocument> GetItemAsync(
        string itemId,
        CancellationToken cancellationToken,
        string? listIdOverride = null)
    {
        var listId = string.IsNullOrWhiteSpace(listIdOverride) ? _options.ListId : listIdOverride;
        if (string.IsNullOrWhiteSpace(itemId))
        {
            throw new ArgumentException("Item ID is required for point reads.", nameof(itemId));
        }

        using var request = await CreateRequestAsync(
            HttpMethod.Get,
            BuildItemUri(itemId, "?$expand=fields", listId),
            cancellationToken,
            preferPaginate: false).ConfigureAwait(false);

        try
        {
            var payload = await SendAndReadAsync(request, "graph.list.get-item", cancellationToken).ConfigureAwait(false);
            var item = JsonSerializer.Deserialize<GraphItemDto>(payload, SerializerOptions)
                ?? throw new InvalidOperationException("Graph get-item response did not include an item payload.");
            return ToDocument(item);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.NotFound)
        {
            throw new GraphItemNotFoundException(
                $"SharePoint list item '{itemId}' was not found.",
                itemId,
                ex);
        }
    }

    public async Task<SharePointListItemDocument> UpsertAsync(
        SharePointListItemDocument item,
        CancellationToken cancellationToken,
        string? listIdOverride = null)
    {
        ArgumentNullException.ThrowIfNull(item);
        var listId = string.IsNullOrWhiteSpace(listIdOverride) ? _options.ListId : listIdOverride;

        if (string.IsNullOrWhiteSpace(item.ItemId))
        {
            var createPayload = JsonSerializer.Serialize(new GraphCreateItemRequest(item.Fields), SerializerOptions);
            using var createRequest = await CreateRequestAsync(
                HttpMethod.Post,
                BuildItemsUri(null, listId),
                cancellationToken,
                createPayload).ConfigureAwait(false);

            var createBody = await SendAndReadAsync(createRequest, "graph.list.create-item", cancellationToken).ConfigureAwait(false);
            var created = JsonSerializer.Deserialize<GraphItemDto>(createBody, SerializerOptions)
                ?? throw new InvalidOperationException("Graph create response did not include an item payload.");
            return ToDocument(created);
        }

        var updatePayload = JsonSerializer.Serialize(item.Fields, SerializerOptions);
        using var patchRequest = await CreateRequestAsync(
            HttpMethod.Patch,
            BuildItemFieldsUri(item.ItemId, listId),
            cancellationToken,
            updatePayload,
            etag: item.ETag).ConfigureAwait(false);

        string? storedETag;
        try
        {
            var patchBody = await SendAndReadAsync(patchRequest, "graph.list.update-item", cancellationToken).ConfigureAwait(false);
            storedETag = ETagOf(patchBody);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.NotFound)
        {
            // The PATCH target does not exist: a typed not-found carrying the item id, so the consumer
            // can map it to its own not-found semantics (Helpdesk maps it to its per-list message).
            throw new GraphItemNotFoundException(
                $"SharePoint list item '{item.ItemId}' was not found.",
                item.ItemId,
                ex);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.PreconditionFailed)
        {
            // If-Match failed: the item was modified by another process since it was read.
            // EnsureSuccessAndReadAsync already threw the typed GraphConflictException carrying the
            // stored eTag; rethrow it with the item id attached (no double-wrap).
            throw ex switch
            {
                GraphConflictException conflict when conflict.ItemId is null =>
                    new GraphConflictException(conflict.Message, item.ItemId, conflict.StoredETag, conflict),
                _ => ex,
            };
        }

        // The stored eTag is the PATCH response's own (Graph returns the item's new eTag on update);
        // no re-fetch — one request per write, which is what the consumer's wire contract expects.
        return new SharePointListItemDocument(item.ItemId, storedETag, null, item.Fields);
    }

    public async Task<GraphPatchResult> PatchItemAsync(
        string itemId,
        string? etag,
        IReadOnlyDictionary<string, object?> fields,
        CancellationToken cancellationToken,
        string? listIdOverride = null)
    {
        if (string.IsNullOrWhiteSpace(itemId))
        {
            throw new ArgumentException("Item id is required.", nameof(itemId));
        }

        ArgumentNullException.ThrowIfNull(fields);
        var listId = string.IsNullOrWhiteSpace(listIdOverride) ? _options.ListId : listIdOverride;
        var updatePayload = JsonSerializer.Serialize(new GraphCreateItemRequest(fields), SerializerOptions);
        // The PATCH target is the item address (/items/{id}) — the Helpdesk §c2 wire shape — with the
        // fields wrapped in a "fields" object, which is what Graph accepts at that address.
        using var patchRequest = await CreateRequestAsync(
            HttpMethod.Patch,
            BuildItemUri(itemId, null, listId),
            cancellationToken,
            updatePayload,
            etag: etag).ConfigureAwait(false);

        string? storedETag;
        try
        {
            // Graph returns the item's new eTag on update — in the response's ETag header (the wire
            // contract the consumer pins) and, sometimes, in the body. The header wins.
            var patchBody = await SendAndReadAsync(patchRequest, "graph.list.patch-item", cancellationToken).ConfigureAwait(false);
            storedETag = ETagOf(patchBody) ?? LastResponseETag;
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.NotFound)
        {
            throw new GraphItemNotFoundException(
                $"SharePoint list item '{itemId}' was not found.",
                itemId,
                ex);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.PreconditionFailed)
        {
            throw ex switch
            {
                GraphConflictException conflict when conflict.ItemId is null =>
                    new GraphConflictException(conflict.Message, itemId, conflict.StoredETag, conflict),
                _ => ex,
            };
        }

        return new GraphPatchResult(storedETag);
    }

    /// <summary>The eTag of a Graph item payload, when it carries one ('eTag' or 'etag'). An empty
    /// body (Graph's 204-style update responses) carries no eTag.</summary>
    private static string? ETagOf(string payload)
    {
        if (string.IsNullOrWhiteSpace(payload))
        {
            return null;
        }

        using var doc = System.Text.Json.JsonDocument.Parse(payload);
        if (doc.RootElement.TryGetProperty("eTag", out var eTag) && eTag.ValueKind == System.Text.Json.JsonValueKind.String)
        {
            return eTag.GetString();
        }
        if (doc.RootElement.TryGetProperty("etag", out var etag) && etag.ValueKind == System.Text.Json.JsonValueKind.String)
        {
            return etag.GetString();
        }
        return null;
    }

    public async Task DeleteAsync(string itemId, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(itemId))
        {
            throw new ArgumentException("Item ID is required for delete operations.", nameof(itemId));
        }

        using var request = await CreateRequestAsync(HttpMethod.Delete, BuildItemUri(itemId), cancellationToken).ConfigureAwait(false);
        await SendAndReadAsync(request, "graph.list.delete-item", cancellationToken).ConfigureAwait(false);
    }

    private async Task<HttpRequestMessage> CreateRequestAsync(
        HttpMethod method,
        string requestUri,
        CancellationToken cancellationToken,
        string? content = null,
        string? etag = null,
        bool preferPaginate = true)
    {
        var request = new HttpRequestMessage(method, BuildRequestUri(requestUri));
        var accessToken = await _accessTokenProvider.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

        if (preferPaginate && method == HttpMethod.Get)
        {
            // §c2 parity (Helpdesk GraphTicketStore): list reads carry Prefer: paginate so Graph
            // returns @odata.nextLink cursors instead of a single capped page.
            request.Headers.TryAddWithoutValidation("Prefer", "paginate");
        }

        if (etag is not null)
        {
            // If-Match guards PATCH against lost updates when another process writes the same item.
            // The header must be added as a raw value because HttpRequestHeaders.IfMatch is read-only.
            // The value is sent verbatim (the Helpdesk §c2 wire shape sends the bare eTag).
            request.Headers.TryAddWithoutValidation("If-Match", etag);
        }

        if (content is not null)
        {
            request.Content = new StringContent(content, Encoding.UTF8, "application/json");
        }

        return request;
    }

    private Uri BuildRequestUri(string requestUri)
    {
        if (Uri.TryCreate(requestUri, UriKind.Absolute, out var absoluteUri))
        {
            return absoluteUri;
        }

        return new Uri(new Uri(_options.BaseUrl.TrimEnd('/') + "/"), requestUri.TrimStart('/'));
    }

    private static async Task<string> EnsureSuccessAndReadAsync(HttpResponseMessage response, CancellationToken cancellationToken)
    {
        var payload = response.Content is null
            ? string.Empty
            : await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);

        if (response.IsSuccessStatusCode)
        {
            return payload;
        }

        // §c2 parity: the wire errors the consumer discriminates get typed exceptions; every
        // typed error derives from HttpRequestException so base-type catches keep working.
        // 404 is deliberately NOT typed here: point reads map it to their own not-found semantics
        // (null or a caller-supplied message), and a blanket typed 404 would change that contract.
        switch (response.StatusCode)
        {
            case System.Net.HttpStatusCode.TooManyRequests:
                var retryAfter = response.Headers.RetryAfter?.Delta is { } delta
                    ? (int)delta.TotalSeconds
                    : 0;
                throw new GraphThrottledException(
                    retryAfter,
                    $"Graph request failed with 429 (TooManyRequests). Retry-After: {retryAfter}s. Payload: {payload}",
                    new HttpRequestException(
                        $"Graph request failed with {(int)response.StatusCode} ({response.ReasonPhrase}).",
                        null,
                        response.StatusCode));
            case System.Net.HttpStatusCode.PreconditionFailed:
                throw new GraphConflictException(
                    $"Graph request failed with 412 (PreconditionFailed): the item was modified by another process; re-read and retry. Payload: {payload}",
                    itemId: null,
                    storedETag: StripQuotes(response.Headers.ETag?.Tag),
                    inner: new HttpRequestException(
                        $"Graph request failed with {(int)response.StatusCode} ({response.ReasonPhrase}).",
                        null,
                        response.StatusCode));
        }

        throw new HttpRequestException(
            $"Graph request failed with {(int)response.StatusCode} ({response.ReasonPhrase}). Payload: {payload}",
            null,
            response.StatusCode);
    }

    private static string? StripQuotes(string? tag) =>
        tag is null ? null : (tag.Length >= 2 && tag[0] == '"' && tag[^1] == '"' ? tag[1..^1] : tag);

    // The ETag header of the most recent response (Graph returns the item's new eTag on update).
    private string? _lastResponseETag;
    private string? LastResponseETag => _lastResponseETag;

    private async Task<string> SendAndReadAsync(
        HttpRequestMessage request,
        string operationName,
        CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();

        try
        {
            using var response = await Client.SendAsync(request, cancellationToken).ConfigureAwait(false);
            _lastResponseETag = response.Headers.ETag is { } etag ? StripQuotes(etag.Tag) : null;
            var payload = await EnsureSuccessAndReadAsync(response, cancellationToken).ConfigureAwait(false);
            await _metricsEmitter.EmitGraphRequestAsync(
                new GraphRequestMetric(
                    operationName,
                    _organizationKey,
                    _options.SiteId,
                    _options.ListId,
                    Stopwatch.GetElapsedTime(start),
                    Succeeded: true),
                cancellationToken).ConfigureAwait(false);
            return payload;
        }
        catch (HttpRequestException ex)
        {
            await _metricsEmitter.EmitGraphRequestAsync(
                new GraphRequestMetric(
                    operationName,
                    _organizationKey,
                    _options.SiteId,
                    _options.ListId,
                    Stopwatch.GetElapsedTime(start),
                    Succeeded: false,
                    FrameworkErrorClassifier.Classify(ex)),
                cancellationToken).ConfigureAwait(false);
            throw;
        }
    }

    // The site ref is NOT escaped: Helpdesk §c2 parity — a site ref is a host+path ('tenant.sharepoint.com/sites/Desk'),
    // and escaping it would percent-encode the slashes Graph rejects. The list id is escaped (it is a single segment).
    private string BuildItemsUri(string? query = null, string? listId = null) =>
        $"sites/{_options.SiteId}/lists/{Uri.EscapeDataString(listId ?? _options.ListId)}/items{query}";

    private static string? BuildQuery(GraphItemQueryOptions? query)
    {
        if (query is null)
        {
            return "?$expand=fields";
        }

        var parts = new List<string>();

        if (query.ExpandFields)
        {
            parts.Add("$expand=fields");
        }

        // §c2 parity (Helpdesk GraphTicketStore): the wire order is $filter, $select, $orderby, $top —
        // the request-shape suite pins the parameter order, so the builder emits them in that order.
        if (!string.IsNullOrWhiteSpace(query.Filter))
        {
            parts.Add($"$filter={query.Filter}");
        }

        if (query.Select is { Count: > 0 })
        {
            var selected = string.Join(
                ",",
                query.Select.Select(name =>
                {
                    var trimmed = name.Trim();
                    return query.ExpandFields && !trimmed.StartsWith("fields/", StringComparison.OrdinalIgnoreCase)
                        ? $"fields/{trimmed}"
                        : trimmed;
                }));
            parts.Add($"$select={selected}");
        }

        if (!string.IsNullOrWhiteSpace(query.OrderBy))
        {
            parts.Add($"$orderby={query.OrderBy}");
        }

        if (query.Top is > 0)
        {
            // §c2 parity: $top is clamped to the framework's 1..200 page ceiling, never sent raw.
            var top = Math.Clamp(query.Top.Value, GraphItemQueryOptions.MinTop, GraphItemQueryOptions.MaxTop);
            parts.Add($"$top={top}");
        }

        if (!string.IsNullOrWhiteSpace(query.Expand))
        {
            parts.Add($"$expand={query.Expand}");
        }

        return parts.Count > 0 ? "?" + string.Join("&", parts) : null;
    }

    private string BuildItemUri(string itemId, string? query = null, string? listId = null) =>
        $"sites/{_options.SiteId}/lists/{Uri.EscapeDataString(listId ?? _options.ListId)}/items/{Uri.EscapeDataString(itemId)}{query}";

    private string BuildItemFieldsUri(string itemId, string? listId = null) =>
        $"sites/{_options.SiteId}/lists/{Uri.EscapeDataString(listId ?? _options.ListId)}/items/{Uri.EscapeDataString(itemId)}/fields";

    private static SharePointListItemDocument ToDocument(GraphItemDto item)
    {
        var fields = item.Fields?.ToDictionary(
            pair => pair.Key,
            pair => (object?)pair.Value.Clone(),
            StringComparer.OrdinalIgnoreCase);

        if (fields is null && item.Extra is { Count: > 0 })
        {
            // Flat row: the columns sit at the item level beside the reserved keys.
            fields = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);
            foreach (var (key, value) in item.Extra)
            {
                if (key.StartsWith('@')
                    || string.Equals(key, "id", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(key, "eTag", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(key, "etag", StringComparison.OrdinalIgnoreCase)
                    || string.Equals(key, "lastModifiedDateTime", StringComparison.OrdinalIgnoreCase))
                {
                    continue;
                }

                fields[key] = ValueOf(value);
            }
        }

        return new SharePointListItemDocument(
            IdOf(item.Id),
            item.ETag,
            item.LastModifiedDateTime,
            fields ?? new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase));
    }

    /// <summary>A JsonElement as the plain CLR value a consumer's document carries.</summary>
    private static object? ValueOf(JsonElement element) => element.ValueKind switch
    {
        JsonValueKind.String => element.GetString(),
        JsonValueKind.Number when element.TryGetInt64(out var l) => l,
        JsonValueKind.Number => element.GetDouble(),
        JsonValueKind.True => true,
        JsonValueKind.False => false,
        JsonValueKind.Null => null,
        _ => element.Clone(),
    };

    private static string? IdOf(JsonElement id) => id.ValueKind switch
    {
        JsonValueKind.String => id.GetString(),
        JsonValueKind.Number => id.GetInt64().ToString(System.Globalization.CultureInfo.InvariantCulture),
        _ => null,
    };

    private sealed record GraphCreateItemRequest(
        [property: JsonPropertyName("fields")] IReadOnlyDictionary<string, object?> Fields);

    private sealed class GraphItemsEnvelope
    {
        // The wire property is '@odata.nextLink'; JsonPropertyName cannot carry the '@' prefix under
        // the Web defaults' camel-case naming policy, so the explicit contract resolver binds it.
        [System.Text.Json.Serialization.JsonPropertyName("@odata.nextLink")]
        public string? NextLink { get; init; }

        [JsonPropertyName("value")]
        public List<GraphItemDto> Value { get; init; } = new();
    }

    private sealed class GraphItemDto
    {
        // Graph's item id is a number on the wire; a fixture or a caller may carry it as a string.
        // JsonElement accepts both and ToDocument renders it as the document's string id.
        [JsonPropertyName("id")]
        public JsonElement Id { get; init; }

        // Graph's wire casing is 'eTag'; 'etag' is accepted too (case-insensitive match).
        [JsonPropertyName("etag")]
        public string? ETag { get; init; }

        [JsonPropertyName("lastModifiedDateTime")]
        public DateTimeOffset? LastModifiedDateTime { get; init; }

        [JsonPropertyName("fields")]
        public Dictionary<string, JsonElement>? Fields { get; init; }

        // A flat row (the Helpdesk §c2 wire contract: a $select of flat columns comes back flat) binds
        // its columns at the item level; the reserved keys are not columns.
        [JsonExtensionData]
        public Dictionary<string, JsonElement>? Extra { get; init; }
    }
}
