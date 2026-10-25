using System.Collections.Concurrent;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class GraphMigrationHistoryStore : IMigrationHistoryStore
{
    private static readonly JsonSerializerOptions SerializerOptions = new(JsonSerializerDefaults.Web);
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IGraphAccessTokenProviderFactory _tokenProviderFactory;
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly GraphMigrationHistoryStoreOptions _options;
    private readonly ConcurrentDictionary<string, string> _historyListIdCache = new(StringComparer.OrdinalIgnoreCase);

    public GraphMigrationHistoryStore(
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphAccessTokenProviderFactory tokenProviderFactory,
        IHttpClientFactory httpClientFactory,
        GraphMigrationHistoryStoreOptions options)
    {
        _configurationRegistry = configurationRegistry;
        _tokenProviderFactory = tokenProviderFactory;
        _httpClientFactory = httpClientFactory;
        _options = options;
    }

    public async Task<IReadOnlyList<MigrationHistoryEntry>> GetHistoryAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        var context = await CreateContextAsync(organizationKey, cancellationToken).ConfigureAwait(false);
        var historyListId = await ResolveHistoryListIdAsync(organizationKey, context, cancellationToken).ConfigureAwait(false);
        var rows = await GetRowsAsync(context, historyListId, organizationKey, listName, cancellationToken).ConfigureAwait(false);
        return rows
            .Select(row => row.Entry)
            .Where(entry =>
                string.Equals(entry.OrganizationKey, organizationKey, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(entry.ListName, listName, StringComparison.OrdinalIgnoreCase))
            .OrderBy(entry => entry.ExecutedAt)
            .ToArray();
    }

    public async Task<MigrationHistoryEntry?> GetLatestSuccessfulAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        var history = await GetHistoryAsync(organizationKey, listName, cancellationToken).ConfigureAwait(false);
        return history
            .Where(entry => entry.Succeeded)
            .OrderByDescending(entry => entry.ExecutedAt)
            .FirstOrDefault();
    }

    public async Task AppendAsync(MigrationHistoryEntry entry, CancellationToken cancellationToken)
    {
        var context = await CreateContextAsync(entry.OrganizationKey, cancellationToken).ConfigureAwait(false);
        var historyListId = await ResolveHistoryListIdAsync(entry.OrganizationKey, context, cancellationToken).ConfigureAwait(false);

        var payload = JsonSerializer.Serialize(
            new
            {
                fields = ToGraphFields(entry),
            },
            SerializerOptions);
        await SendGraphAsync(
                context,
                HttpMethod.Post,
                BuildItemsUri(context.Options.SiteId, historyListId),
                cancellationToken,
                payload)
            .ConfigureAwait(false);

        await ApplyRetentionAsync(entry.OrganizationKey, entry.ListName, context, historyListId, cancellationToken).ConfigureAwait(false);
    }

    private async Task ApplyRetentionAsync(
        string organizationKey,
        string listName,
        GraphContext context,
        string historyListId,
        CancellationToken cancellationToken)
    {
        var retention = _options.RetentionPolicy;
        if (retention.MaxEntriesPerScope <= 0 && retention.MaxAgeDays is null)
        {
            return;
        }

        var rows = await GetRowsAsync(context, historyListId, organizationKey, listName, cancellationToken).ConfigureAwait(false);
        var scopeRows = rows
            .Where(row =>
                string.Equals(row.Entry.OrganizationKey, organizationKey, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(row.Entry.ListName, listName, StringComparison.OrdinalIgnoreCase))
            .OrderByDescending(row => row.Entry.ExecutedAt)
            .ToList();

        var threshold = retention.MaxAgeDays is null
            ? (DateTimeOffset?)null
            : DateTimeOffset.UtcNow.AddDays(-retention.MaxAgeDays.Value);
        var keep = new HashSet<string>(StringComparer.OrdinalIgnoreCase);
        var keptCount = 0;
        foreach (var row in scopeRows)
        {
            if (threshold is not null && row.Entry.ExecutedAt < threshold.Value)
            {
                continue;
            }

            if (retention.MaxEntriesPerScope > 0 && keptCount >= retention.MaxEntriesPerScope)
            {
                continue;
            }

            keep.Add(row.ItemId);
            keptCount++;
        }

        foreach (var row in scopeRows)
        {
            if (keep.Contains(row.ItemId))
            {
                continue;
            }

            await SendGraphAsync(
                    context,
                    HttpMethod.Delete,
                    BuildItemUri(context.Options.SiteId, historyListId, row.ItemId),
                    cancellationToken)
                .ConfigureAwait(false);
        }
    }

    private async Task<IReadOnlyList<HistoryRow>> GetRowsAsync(
        GraphContext context,
        string historyListId,
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        // Scope the read server-side so one organization's history does not pull every
        // organization's rows from the shared history list; callers keep their in-memory
        // scope filter as a second line of defence.
        var itemsUri = BuildItemsUri(context.Options.SiteId, historyListId);
        var scopedUrl = itemsUri + "?$expand=fields" + BuildScopeFilter(organizationKey, listName);

        try
        {
            return await ReadItemsPagesAsync(context, scopedUrl, cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == System.Net.HttpStatusCode.BadRequest)
        {
            // A history list created outside this library may not expose filterable
            // OrganizationKey/ListName columns; fall back to the unscoped read, which
            // the callers still narrow to scope in memory.
            var unscopedUrl = itemsUri + "?$expand=fields";
            return await ReadItemsPagesAsync(context, unscopedUrl, cancellationToken).ConfigureAwait(false);
        }
    }

    private async Task<IReadOnlyList<HistoryRow>> ReadItemsPagesAsync(
        GraphContext context,
        string firstPageUrl,
        CancellationToken cancellationToken)
    {
        var rows = new List<HistoryRow>();
        string? pageUrl = firstPageUrl;
        while (pageUrl is not null)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var (payload, _) = await SendGraphAsync(
                    context,
                    HttpMethod.Get,
                    pageUrl,
                    cancellationToken)
                .ConfigureAwait(false);

            using var document = JsonDocument.Parse(payload);
            rows.AddRange(ParseItemsPage(document.RootElement));
            pageUrl = TryGetString(document.RootElement, "@odata.nextLink");
        }

        return rows;
    }

    private static List<HistoryRow> ParseItemsPage(JsonElement root)
    {
        var rows = new List<HistoryRow>();
        if (!root.TryGetProperty("value", out var value) ||
            value.ValueKind != JsonValueKind.Array)
        {
            return rows;
        }

        foreach (var element in value.EnumerateArray())
        {
            var itemId = TryGetString(element, "id");
            if (string.IsNullOrWhiteSpace(itemId) ||
                !element.TryGetProperty("fields", out var fields) ||
                fields.ValueKind != JsonValueKind.Object)
            {
                continue;
            }

            var entry = TryParseEntry(fields);
            if (entry is null)
            {
                continue;
            }

            rows.Add(new HistoryRow(itemId, entry));
        }

        return rows;
    }

    private static string BuildScopeFilter(string organizationKey, string listName)
    {
        static string Quote(string value) => $"'{value.Replace("'", "''", StringComparison.Ordinal)}'";

        return $"&$filter=OrganizationKey eq {Quote(organizationKey)} and ListName eq {Quote(listName)}";
    }

    private async Task<string> ResolveHistoryListIdAsync(
        string organizationKey,
        GraphContext context,
        CancellationToken cancellationToken)
    {
        if (!string.IsNullOrWhiteSpace(_options.HistoryListId))
        {
            return _options.HistoryListId;
        }

        if (_historyListIdCache.TryGetValue(organizationKey, out var cached))
        {
            return cached;
        }

        var escapedListName = _options.HistoryListName.Replace("'", "''", StringComparison.Ordinal);
        var (payload, _) = await SendGraphAsync(
                context,
                HttpMethod.Get,
                $"sites/{Uri.EscapeDataString(context.Options.SiteId)}/lists?$select=id,displayName&$filter=displayName eq '{escapedListName}'",
                cancellationToken)
            .ConfigureAwait(false);
        using var document = JsonDocument.Parse(payload);
        var listId = document.RootElement.TryGetProperty("value", out var value) &&
                     value.ValueKind == JsonValueKind.Array
            ? value.EnumerateArray().Select(item => TryGetString(item, "id")).FirstOrDefault(id => !string.IsNullOrWhiteSpace(id))
            : null;
        if (string.IsNullOrWhiteSpace(listId))
        {
            throw new InvalidOperationException(
                $"Migration history list '{_options.HistoryListName}' was not found. Configure {nameof(GraphMigrationHistoryStoreOptions.HistoryListId)} or create the list.");
        }

        _historyListIdCache[organizationKey] = listId;
        return listId;
    }

    private async Task<GraphContext> CreateContextAsync(string organizationKey, CancellationToken cancellationToken)
    {
        var options = _configurationRegistry.Get(organizationKey);
        var accessToken = await _tokenProviderFactory.Create(organizationKey)
            .GetAccessTokenAsync(cancellationToken)
            .ConfigureAwait(false);
        return new GraphContext(options, accessToken);
    }

    private async Task<(string Payload, string? CorrelationId)> SendGraphAsync(
        GraphContext context,
        HttpMethod method,
        string requestUri,
        CancellationToken cancellationToken,
        string? jsonBody = null)
    {
        using var request = new HttpRequestMessage(method, BuildRequestUri(context.Options.BaseUrl, requestUri));
        request.Headers.Authorization = new AuthenticationHeaderValue("Bearer", context.AccessToken);
        request.Headers.Accept.Add(new MediaTypeWithQualityHeaderValue("application/json"));
        if (jsonBody is not null)
        {
            request.Content = new StringContent(jsonBody, Encoding.UTF8, "application/json");
        }

        var httpClient = _httpClientFactory.CreateClient("JamLabs.SharePoint.Lists.Graph");
        using var response = await httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
        var payload = response.Content is null
            ? string.Empty
            : await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
        var correlationId = response.Headers.TryGetValues("request-id", out var values)
            ? values.FirstOrDefault()
            : null;

        if (!response.IsSuccessStatusCode)
        {
            throw new HttpRequestException(
                $"Graph request failed with {(int)response.StatusCode} ({response.ReasonPhrase}). Payload: {payload}",
                null,
                response.StatusCode);
        }

        return (payload, correlationId);
    }

    private static Dictionary<string, object?> ToGraphFields(MigrationHistoryEntry entry)
    {
        return new Dictionary<string, object?>
        {
            ["Title"] = $"{entry.OrganizationKey}:{entry.ListName}:{entry.ToVersion}",
            ["OrganizationKey"] = entry.OrganizationKey,
            ["ListName"] = entry.ListName,
            ["ModelName"] = entry.ModelName,
            ["FromVersion"] = entry.FromVersion,
            ["ToVersion"] = entry.ToVersion,
            ["ExecutedAt"] = entry.ExecutedAt.ToString("O"),
            ["Succeeded"] = entry.Succeeded,
            ["StepsJson"] = JsonSerializer.Serialize(entry.Steps, SerializerOptions),
            ["WarningsJson"] = JsonSerializer.Serialize(entry.Warnings, SerializerOptions),
            ["ErrorsJson"] = JsonSerializer.Serialize(entry.Errors, SerializerOptions),
            ["RollbackGuidance"] = entry.RollbackGuidance,
        };
    }

    private static MigrationHistoryEntry? TryParseEntry(JsonElement fields)
    {
        try
        {
            var organizationKey = TryGetString(fields, "OrganizationKey");
            var listName = TryGetString(fields, "ListName");
            var modelName = TryGetString(fields, "ModelName");
            var toVersion = TryGetString(fields, "ToVersion");
            var executedAtRaw = TryGetString(fields, "ExecutedAt");
            if (string.IsNullOrWhiteSpace(organizationKey) ||
                string.IsNullOrWhiteSpace(listName) ||
                string.IsNullOrWhiteSpace(modelName) ||
                string.IsNullOrWhiteSpace(toVersion) ||
                string.IsNullOrWhiteSpace(executedAtRaw))
            {
                return null;
            }

            var executedAt = DateTimeOffset.Parse(executedAtRaw);
            var succeeded = TryGetBoolean(fields, "Succeeded");
            var steps = DeserializeJsonOrDefault<List<MigrationStepResult>>(TryGetString(fields, "StepsJson")) ?? new List<MigrationStepResult>();
            var warnings = DeserializeJsonOrDefault<List<string>>(TryGetString(fields, "WarningsJson")) ?? new List<string>();
            var errors = DeserializeJsonOrDefault<List<string>>(TryGetString(fields, "ErrorsJson")) ?? new List<string>();

            return new MigrationHistoryEntry(
                organizationKey,
                listName,
                modelName,
                TryGetString(fields, "FromVersion"),
                toVersion,
                executedAt,
                succeeded,
                steps,
                warnings,
                errors,
                TryGetString(fields, "RollbackGuidance") ?? string.Empty);
        }
        catch
        {
            return null;
        }
    }

    private static T? DeserializeJsonOrDefault<T>(string? json)
    {
        if (string.IsNullOrWhiteSpace(json))
        {
            return default;
        }

        try
        {
            return JsonSerializer.Deserialize<T>(json, SerializerOptions);
        }
        catch
        {
            return default;
        }
    }

    private static bool TryGetBoolean(JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var value))
        {
            return false;
        }

        return value.ValueKind switch
        {
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            JsonValueKind.String when bool.TryParse(value.GetString(), out var parsed) => parsed,
            _ => false,
        };
    }

    private static string? TryGetString(JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var value))
        {
            return null;
        }

        return value.ValueKind switch
        {
            JsonValueKind.String => value.GetString(),
            JsonValueKind.Number => value.GetRawText(),
            JsonValueKind.True => bool.TrueString,
            JsonValueKind.False => bool.FalseString,
            _ => null,
        };
    }

    private static string BuildItemsUri(string siteId, string listId) =>
        $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(listId)}/items";

    private static string BuildItemUri(string siteId, string listId, string itemId) =>
        $"sites/{Uri.EscapeDataString(siteId)}/lists/{Uri.EscapeDataString(listId)}/items/{Uri.EscapeDataString(itemId)}";

    private static Uri BuildRequestUri(string baseUrl, string requestUri)
    {
        if (Uri.TryCreate(requestUri, UriKind.Absolute, out var absoluteUri))
        {
            return absoluteUri;
        }

        return new Uri(new Uri(baseUrl.TrimEnd('/') + "/"), requestUri.TrimStart('/'));
    }

    private readonly record struct GraphContext(SharePointListOptions Options, string AccessToken);
    private readonly record struct HistoryRow(string ItemId, MigrationHistoryEntry Entry);
}
