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
    private readonly IMetricsEmitter _metricsEmitter;
    private readonly SharePointListOptions _options;
    private readonly string _organizationKey;

    public GraphSharePointListClient(
        HttpClient httpClient,
        SharePointListOptions options,
        string organizationKey,
        IGraphAccessTokenProvider accessTokenProvider,
        IMetricsEmitter metricsEmitter)
    {
        _httpClient = httpClient;
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _organizationKey = organizationKey;
        _accessTokenProvider = accessTokenProvider;
        _metricsEmitter = metricsEmitter;
    }

    public async Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(CancellationToken cancellationToken)
    {
        return await GetItemsAsync(query: null, cancellationToken).ConfigureAwait(false);
    }

    public async Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(
        GraphItemQueryOptions? query,
        CancellationToken cancellationToken)
    {
        var items = new List<SharePointListItemDocument>();
        var requestUri = BuildItemsUri(BuildQuery(query));

        while (!string.IsNullOrWhiteSpace(requestUri))
        {
            using var request = await CreateRequestAsync(
                HttpMethod.Get,
                requestUri,
                cancellationToken).ConfigureAwait(false);

            var payload = await SendAndReadAsync(request, "graph.list.read.page", cancellationToken).ConfigureAwait(false);
            var envelope = JsonSerializer.Deserialize<GraphItemsEnvelope>(payload, SerializerOptions) ?? new GraphItemsEnvelope();

            items.AddRange(envelope.Value.Select(ToDocument));
            requestUri = envelope.NextLink;
        }

        return items;
    }

    public async Task<SharePointListItemDocument> GetItemAsync(string itemId, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(itemId))
        {
            throw new ArgumentException("Item ID is required for point reads.", nameof(itemId));
        }

        using var request = await CreateRequestAsync(
            HttpMethod.Get,
            BuildItemUri(itemId, "?$expand=fields"),
            cancellationToken).ConfigureAwait(false);

        try
        {
            var payload = await SendAndReadAsync(request, "graph.list.get-item", cancellationToken).ConfigureAwait(false);
            var item = JsonSerializer.Deserialize<GraphItemDto>(payload, SerializerOptions)
                ?? throw new InvalidOperationException("Graph get-item response did not include an item payload.");
            return ToDocument(item);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.NotFound)
        {
            throw new InvalidOperationException($"SharePoint list item '{itemId}' was not found.", ex);
        }
    }

    public async Task<SharePointListItemDocument> UpsertAsync(SharePointListItemDocument item, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(item);

        if (string.IsNullOrWhiteSpace(item.ItemId))
        {
            var createPayload = JsonSerializer.Serialize(new GraphCreateItemRequest(item.Fields), SerializerOptions);
            using var createRequest = await CreateRequestAsync(
                HttpMethod.Post,
                BuildItemsUri(),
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
            BuildItemFieldsUri(item.ItemId),
            cancellationToken,
            updatePayload,
            etag: item.ETag).ConfigureAwait(false);

        try
        {
            await SendAndReadAsync(patchRequest, "graph.list.update-item", cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.PreconditionFailed)
        {
            // If-Match failed: the item was modified by another process since it was read.
            throw new InvalidOperationException(
                $"Graph item {item.ItemId} was modified by another process; the update was rejected (412 precondition failed). Re-read the item and retry.",
                ex);
        }

        using var fetchRequest = await CreateRequestAsync(
            HttpMethod.Get,
            BuildItemUri(item.ItemId, "?$expand=fields"),
            cancellationToken).ConfigureAwait(false);

        var fetchBody = await SendAndReadAsync(fetchRequest, "graph.list.fetch-item", cancellationToken).ConfigureAwait(false);
        var fetched = JsonSerializer.Deserialize<GraphItemDto>(fetchBody, SerializerOptions)
            ?? throw new InvalidOperationException("Graph fetch response did not include an item payload.");
        return ToDocument(fetched);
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
        string? etag = null)
    {
        var request = new HttpRequestMessage(method, BuildRequestUri(requestUri));
        var accessToken = await _accessTokenProvider.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", accessToken);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));

        if (etag is not null)
        {
            // If-Match guards PATCH against lost updates when another process writes the same item.
            // The header must be added as a raw value because HttpRequestHeaders.IfMatch is read-only.
            var etagValue = etag.Trim('"');
            request.Headers.TryAddWithoutValidation("If-Match", $"\"{etagValue}\"");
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

        throw new HttpRequestException(
            $"Graph request failed with {(int)response.StatusCode} ({response.ReasonPhrase}). Payload: {payload}",
            null,
            response.StatusCode);
    }

    private async Task<string> SendAndReadAsync(
        HttpRequestMessage request,
        string operationName,
        CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();

        try
        {
            using var response = await _httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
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

    private string BuildItemsUri(string? query = null) =>
        $"sites/{Uri.EscapeDataString(_options.SiteId)}/lists/{Uri.EscapeDataString(_options.ListId)}/items{query}";

    private static string? BuildQuery(GraphItemQueryOptions? query)
    {
        if (query is null)
        {
            return "?$expand=fields";
        }

        var parts = new List<string> { "$expand=fields" };

        if (query.Top is > 0)
        {
            parts.Add($"$top={query.Top.Value}");
        }

        if (query.Select is { Count: > 0 })
        {
            var selected = string.Join(
                ",",
                query.Select.Select(name =>
                {
                    var trimmed = name.Trim();
                    return trimmed.StartsWith("fields/", StringComparison.OrdinalIgnoreCase)
                        ? trimmed
                        : $"fields/{trimmed}";
                }));
            parts.Add($"$select={selected}");
        }

        if (!string.IsNullOrWhiteSpace(query.OrderBy))
        {
            parts.Add($"$orderby={query.OrderBy}");
        }

        if (!string.IsNullOrWhiteSpace(query.Filter))
        {
            parts.Add($"$filter={query.Filter}");
        }

        return "?" + string.Join("&", parts);
    }

    private string BuildItemUri(string itemId, string? query = null) =>
        $"sites/{Uri.EscapeDataString(_options.SiteId)}/lists/{Uri.EscapeDataString(_options.ListId)}/items/{Uri.EscapeDataString(itemId)}{query}";

    private string BuildItemFieldsUri(string itemId) =>
        $"sites/{Uri.EscapeDataString(_options.SiteId)}/lists/{Uri.EscapeDataString(_options.ListId)}/items/{Uri.EscapeDataString(itemId)}/fields";

    private static SharePointListItemDocument ToDocument(GraphItemDto item)
    {
        var fields = item.Fields?.ToDictionary(
            pair => pair.Key,
            pair => (object?)pair.Value.Clone(),
            StringComparer.OrdinalIgnoreCase) ?? new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

        return new SharePointListItemDocument(item.Id, item.ETag, item.LastModifiedDateTime, fields);
    }

    private sealed record GraphCreateItemRequest(
        [property: JsonPropertyName("fields")] IReadOnlyDictionary<string, object?> Fields);

    private sealed class GraphItemsEnvelope
    {
        [JsonPropertyName("@odata.nextLink")]
        public string? NextLink { get; init; }

        [JsonPropertyName("value")]
        public List<GraphItemDto> Value { get; init; } = new();
    }

    private sealed class GraphItemDto
    {
        [JsonPropertyName("id")]
        public string? Id { get; init; }

        [JsonPropertyName("eTag")]
        public string? ETag { get; init; }

        [JsonPropertyName("lastModifiedDateTime")]
        public DateTimeOffset? LastModifiedDateTime { get; init; }

        [JsonPropertyName("fields")]
        public Dictionary<string, JsonElement>? Fields { get; init; }
    }
}
