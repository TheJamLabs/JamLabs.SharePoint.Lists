using System.Collections.Concurrent;
using System.Net;
using System.Net.Http.Headers;
using System.Text;
using System.Text.Json;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Provisioning;

public sealed class GraphSchemaProvisioningAdapter : ISchemaInventoryProvider, IProvisioningOperationExecutor
{
    private static readonly JsonSerializerOptions SerializerOptions = new(JsonSerializerDefaults.Web);
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IGraphAccessTokenProviderFactory _tokenProviderFactory;
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly HttpMessageHandler? _handlerOverride;
    private readonly ConcurrentDictionary<string, string> _listIdCache = new(StringComparer.OrdinalIgnoreCase);

    public GraphSchemaProvisioningAdapter(
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphAccessTokenProviderFactory tokenProviderFactory,
        IHttpClientFactory httpClientFactory)
        : this(configurationRegistry, tokenProviderFactory, httpClientFactory, handlerOverride: null)
    {
    }

    /// <summary>
    /// Test seam (W-044, mirrors the §c2 gap-9 seam on <c>GraphSharePointListClient</c>): when
    /// <paramref name="handlerOverride"/> is supplied, every Graph call the adapter makes goes through that
    /// <see cref="HttpMessageHandler"/> instead of the registered named HttpClient, so tests can stand a fake
    /// handler in for the wire without reworking the resilience registration.
    /// </summary>
    public GraphSchemaProvisioningAdapter(
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphAccessTokenProviderFactory tokenProviderFactory,
        IHttpClientFactory httpClientFactory,
        HttpMessageHandler? handlerOverride)
    {
        _configurationRegistry = configurationRegistry;
        _tokenProviderFactory = tokenProviderFactory;
        _httpClientFactory = httpClientFactory;
        _handlerOverride = handlerOverride;
    }

    private static bool? TryGetNestedBoolean(JsonElement element, string objectProperty, string nestedProperty)
    {
        if (!element.TryGetProperty(objectProperty, out var nested) || nested.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        if (!nested.TryGetProperty(nestedProperty, out var value))
        {
            return null;
        }

        return value.ValueKind switch
        {
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            _ => null,
        };
    }

    private static string? TryGetNestedString(JsonElement element, string objectProperty, string nestedProperty)
    {
        if (!element.TryGetProperty(objectProperty, out var nested) || nested.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        return TryGetString(nested, nestedProperty);
    }

    public async Task<ExistingListSchema?> GetCurrentSchemaAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true)
    {
        var context = await CreateContextAsync(organizationKey, cancellationToken).ConfigureAwait(false);
        GraphListSummary? list = null;
        if (!string.IsNullOrWhiteSpace(listId))
        {
            list = new GraphListSummary(listId, listName);
        }
        else if (enableNameFallback)
        {
            list = await FindListByNameAsync(context, listName, cancellationToken).ConfigureAwait(false);
        }
        else
        {
            throw new InvalidOperationException(
                $"ListId-first provisioning is enabled and no list ID was provided for '{listName}'.");
        }

        if (list is null)
        {
            return null;
        }

        CacheListId(organizationKey, listName, list.Id);
        var columns = await ExecuteWithStaleListIdRecoveryAsync(
                organizationKey,
                context,
                listName,
                list.Id,
                (id, ct) => GetColumnsAsync(context, id, ct),
                cancellationToken)
            .ConfigureAwait(false);
        return new ExistingListSchema(list.DisplayName ?? listName, columns);
    }

    public async Task<ProvisioningExecutionOutcome> ExecuteAsync(
        string organizationKey,
        SchemaReconciliationOperation operation,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true)
    {
        var context = await CreateContextAsync(organizationKey, cancellationToken).ConfigureAwait(false);

        return operation.OperationType switch
        {
            SchemaReconciliationOperationType.CreateList => await CreateListAsync(
                organizationKey,
                context,
                operation.ListName,
                cancellationToken).ConfigureAwait(false),
            SchemaReconciliationOperationType.CreateColumn => await CreateColumnAsync(
                organizationKey,
                context,
                operation,
                listId,
                enableNameFallback,
                cancellationToken).ConfigureAwait(false),
            SchemaReconciliationOperationType.UpdateColumn => await UpdateColumnAsync(
                organizationKey,
                context,
                operation,
                listId,
                enableNameFallback,
                cancellationToken).ConfigureAwait(false),
            _ => new ProvisioningExecutionOutcome(
                ProvisioningOperationStatus.NoOp,
                CorrelationId: null,
                Message: $"No execution required for operation type '{operation.OperationType}'."),
        };
    }

    private async Task<GraphContext> CreateContextAsync(string organizationKey, CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        var options = _configurationRegistry.Get(organizationKey);
        var tokenProvider = _tokenProviderFactory.Create(organizationKey);
        var token = await tokenProvider.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
        return new GraphContext(options, token);
    }

    private async Task<ProvisioningExecutionOutcome> CreateListAsync(
        string organizationKey,
        GraphContext context,
        string listName,
        CancellationToken cancellationToken)
    {
        var payload = JsonSerializer.Serialize(new
        {
            displayName = listName,
            list = new
            {
                template = "genericList",
            },
        }, SerializerOptions);

        string? correlationId;
        try
        {
            (_, correlationId) = await SendGraphAsync(
                context,
                HttpMethod.Post,
                $"sites/{Uri.EscapeDataString(context.Options.SiteId)}/lists",
                cancellationToken,
                payload).ConfigureAwait(false);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.Conflict)
        {
            var existing = await FindListByNameAsync(context, listName, cancellationToken).ConfigureAwait(false);
            if (existing is not null)
            {
                CacheListId(organizationKey, listName, existing.Id);
            }

            return new ProvisioningExecutionOutcome(
                ProvisioningOperationStatus.NoOp,
                CorrelationId: null,
                Message: $"List '{listName}' already exists.");
        }

        _listIdCache.TryRemove(BuildListCacheKey(organizationKey, listName), out _);
        return new ProvisioningExecutionOutcome(
            ProvisioningOperationStatus.Applied,
            correlationId,
            $"Created list '{listName}'.");
    }

    private async Task<ProvisioningExecutionOutcome> CreateColumnAsync(
        string organizationKey,
        GraphContext context,
        SchemaReconciliationOperation operation,
        string? listId,
        bool enableNameFallback,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(operation.ColumnName))
        {
            throw new InvalidOperationException("CreateColumn operation requires a column name.");
        }

        var resolvedListId = await ResolveListIdAsync(
                organizationKey,
                context,
                operation.ListName,
                listId,
                enableNameFallback,
                cancellationToken)
            .ConfigureAwait(false);
        var payload = BuildCreateColumnPayload(operation);
        string? correlationId;
        try
        {
            (_, correlationId) = await ExecuteWithStaleListIdRecoveryAsync(
                    organizationKey,
                    context,
                    operation.ListName,
                    resolvedListId,
                    (id, ct) => SendGraphAsync(
                        context,
                        HttpMethod.Post,
                        $"sites/{Uri.EscapeDataString(context.Options.SiteId)}/lists/{Uri.EscapeDataString(id)}/columns",
                        ct,
                        JsonSerializer.Serialize(payload, SerializerOptions)),
                    cancellationToken)
                .ConfigureAwait(false);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.Conflict)
        {
            return new ProvisioningExecutionOutcome(
                ProvisioningOperationStatus.NoOp,
                CorrelationId: null,
                Message: $"Column '{operation.ColumnName}' already exists.");
        }

        return new ProvisioningExecutionOutcome(
            ProvisioningOperationStatus.Applied,
            correlationId,
            $"Created column '{operation.ColumnName}'.");
    }

    private async Task<ProvisioningExecutionOutcome> UpdateColumnAsync(
        string organizationKey,
        GraphContext context,
        SchemaReconciliationOperation operation,
        string? listId,
        bool enableNameFallback,
        CancellationToken cancellationToken)
    {
        if (string.IsNullOrWhiteSpace(operation.ColumnName))
        {
            throw new InvalidOperationException("UpdateColumn operation requires a column name.");
        }

        var resolvedListId = await ResolveListIdAsync(
                organizationKey,
                context,
                operation.ListName,
                listId,
                enableNameFallback,
                cancellationToken)
            .ConfigureAwait(false);

        var payload = BuildUpdateColumnPayload(operation);
        if (payload.Count == 0)
        {
            return new ProvisioningExecutionOutcome(
                ProvisioningOperationStatus.NoOp,
                CorrelationId: null,
                Message: $"No mutable properties changed for '{operation.ColumnName}'.");
        }

        var (_, correlationId) = await ExecuteWithStaleListIdRecoveryAsync(
                organizationKey,
                context,
                operation.ListName,
                resolvedListId,
                async (id, ct) =>
                {
                    var columnId = await ResolveColumnIdAsync(context, id, operation.ColumnName!, ct).ConfigureAwait(false);
                    if (string.IsNullOrWhiteSpace(columnId))
                    {
                        throw new InvalidOperationException(
                            $"Column '{operation.ColumnName}' was not found in list '{operation.ListName}'.");
                    }

                    return await SendGraphAsync(
                        context,
                        HttpMethod.Patch,
                        $"sites/{Uri.EscapeDataString(context.Options.SiteId)}/lists/{Uri.EscapeDataString(id)}/columns/{Uri.EscapeDataString(columnId)}",
                        ct,
                        JsonSerializer.Serialize(payload, SerializerOptions)).ConfigureAwait(false);
                },
                cancellationToken)
            .ConfigureAwait(false);

        return new ProvisioningExecutionOutcome(
            ProvisioningOperationStatus.Applied,
            correlationId,
            $"Updated column '{operation.ColumnName}'.");
    }

    private async Task<string> ResolveListIdAsync(
        string organizationKey,
        GraphContext context,
        string listName,
        string? listId,
        bool enableNameFallback,
        CancellationToken cancellationToken)
    {
        if (!string.IsNullOrWhiteSpace(listId))
        {
            return listId;
        }

        if (!enableNameFallback)
        {
            throw new InvalidOperationException(
                $"ListId-first provisioning is enabled and no list ID was provided for '{listName}'.");
        }

        var cacheKey = BuildListCacheKey(organizationKey, listName);
        if (_listIdCache.TryGetValue(cacheKey, out var cached))
        {
            return cached;
        }

        var list = await FindListByNameAsync(context, listName, cancellationToken).ConfigureAwait(false)
            ?? throw new InvalidOperationException($"List '{listName}' was not found.");

        _listIdCache[cacheKey] = list.Id;
        return list.Id;
    }

    private async Task<T> ExecuteWithStaleListIdRecoveryAsync<T>(
        string organizationKey,
        GraphContext context,
        string listName,
        string listId,
        Func<string, CancellationToken, Task<T>> action,
        CancellationToken cancellationToken)
    {
        try
        {
            return await action(listId, cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException ex) when (ex.StatusCode == HttpStatusCode.NotFound)
        {
            // A cached list ID can outlive the list it resolves to; drop the cache entry,
            // re-resolve by name, and retry once with the fresh ID.
            var cacheKey = BuildListCacheKey(organizationKey, listName);
            _listIdCache.TryRemove(cacheKey, out _);
            var freshList = await FindListByNameAsync(context, listName, cancellationToken).ConfigureAwait(false)
                ?? throw new InvalidOperationException($"List '{listName}' was not found after a stale list ID was detected.");
            _listIdCache[cacheKey] = freshList.Id;
            return await action(freshList.Id, cancellationToken).ConfigureAwait(false);
        }
    }

    private async Task<string?> ResolveColumnIdAsync(
        GraphContext context,
        string listId,
        string columnName,
        CancellationToken cancellationToken)
    {
        var columns = await GetColumnsRawAsync(context, listId, cancellationToken).ConfigureAwait(false);
        var match = columns.FirstOrDefault(column =>
        {
            var name = TryGetString(column, "name");
            return string.Equals(name, columnName, StringComparison.OrdinalIgnoreCase);
        });

        return match.ValueKind == JsonValueKind.Undefined ? null : TryGetString(match, "id");
    }

    private async Task<GraphListSummary?> FindListByNameAsync(
        GraphContext context,
        string listName,
        CancellationToken cancellationToken)
    {
        var escapedListName = listName.Replace("'", "''", StringComparison.Ordinal);
        var requestUri =
            $"sites/{Uri.EscapeDataString(context.Options.SiteId)}/lists?$select=id,displayName&$filter=displayName eq '{escapedListName}'";

        var (payload, _) = await SendGraphAsync(
            context,
            HttpMethod.Get,
            requestUri,
            cancellationToken).ConfigureAwait(false);

        using var document = JsonDocument.Parse(payload);
        if (!document.RootElement.TryGetProperty("value", out var value) || value.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        foreach (var item in value.EnumerateArray())
        {
            var id = TryGetString(item, "id");
            if (string.IsNullOrWhiteSpace(id))
            {
                continue;
            }

            return new GraphListSummary(id, TryGetString(item, "displayName"));
        }

        return null;
    }

    private async Task<IReadOnlyList<ExistingColumnSchema>> GetColumnsAsync(
        GraphContext context,
        string listId,
        CancellationToken cancellationToken)
    {
        var columns = await GetColumnsRawAsync(context, listId, cancellationToken).ConfigureAwait(false);
        var results = new List<ExistingColumnSchema>();

        foreach (var column in columns)
        {
            var internalName = TryGetString(column, "name");
            if (string.IsNullOrWhiteSpace(internalName))
            {
                continue;
            }

            var type = DetectColumnType(column);
            var required = TryGetBoolean(column, "required");
            var indexed = TryGetBoolean(column, "indexed");
            var isUnique = TryGetBoolean(column, "enforceUniqueValues");
            var defaultValue = TryGetDefaultValue(column);
            var allowMultipleSelection = TryGetNestedBoolean(column, "personOrGroup", "allowMultipleSelection")
                                         ?? TryGetNestedBoolean(column, "lookup", "allowMultipleValues");
            var lookupListId = TryGetNestedString(column, "lookup", "listId");
            var lookupField = TryGetNestedString(column, "lookup", "columnName");
            var indexPolicy = TryGetString(column, "indexPolicy");
            var contentTypeId = TryGetFirstContentTypeId(column);
            var choices = type == SharePointColumnType.Choice ? TryGetChoices(column) : null;

            results.Add(new ExistingColumnSchema(
                internalName,
                type,
                required,
                defaultValue,
                indexed,
                isUnique,
                allowMultipleSelection,
                lookupListId,
                lookupField,
                indexPolicy,
                contentTypeId,
                choices));
        }

        return results;
    }

    private async Task<IReadOnlyList<JsonElement>> GetColumnsRawAsync(
        GraphContext context,
        string listId,
        CancellationToken cancellationToken)
    {
        var requestUri =
            $"sites/{Uri.EscapeDataString(context.Options.SiteId)}/lists/{Uri.EscapeDataString(listId)}/columns";

        var (payload, _) = await SendGraphAsync(
            context,
            HttpMethod.Get,
            requestUri,
            cancellationToken).ConfigureAwait(false);

        using var document = JsonDocument.Parse(payload);
        if (!document.RootElement.TryGetProperty("value", out var value) || value.ValueKind != JsonValueKind.Array)
        {
            return Array.Empty<JsonElement>();
        }

        return value.EnumerateArray().Select(item => item.Clone()).ToArray();
    }

    private static SharePointColumnType DetectColumnType(JsonElement column)
    {
        if (HasObjectProperty(column, "personOrGroup"))
        {
            return SharePointColumnType.PersonOrGroup;
        }

        if (HasObjectProperty(column, "lookup"))
        {
            return SharePointColumnType.Lookup;
        }

        if (HasObjectProperty(column, "choice"))
        {
            return SharePointColumnType.Choice;
        }

        // The live Graph fields API (GET .../fields, W-044) does not echo the nested choice object on a
        // read; it carries the choice set as a sibling "choiceChoices" array instead. Treat a non-empty
        // choiceChoices array as a choice column so the read side sees the live shape, not just the fixture.
        if (column.TryGetProperty("choiceChoices", out var liveChoices) &&
            liveChoices.ValueKind == JsonValueKind.Array &&
            liveChoices.GetArrayLength() > 0)
        {
            return SharePointColumnType.Choice;
        }

        if (HasObjectProperty(column, "number"))
        {
            return SharePointColumnType.Number;
        }

        if (HasObjectProperty(column, "dateTime"))
        {
            return SharePointColumnType.DateTime;
        }

        if (HasObjectProperty(column, "boolean"))
        {
            return SharePointColumnType.Boolean;
        }

        if (column.TryGetProperty("text", out var text) && text.ValueKind == JsonValueKind.Object)
        {
            var multiline = TryGetBoolean(text, "allowMultipleLines");
            return multiline ? SharePointColumnType.MultilineText : SharePointColumnType.Text;
        }

        return SharePointColumnType.Text;
    }

    private static Dictionary<string, object?> BuildCreateColumnPayload(SchemaReconciliationOperation operation)
    {
        var payload = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase)
        {
            ["name"] = operation.ColumnName,
            ["required"] = TryParseBoolean(operation.Details, "required", fallback: false),
            ["indexed"] = TryParseBoolean(operation.Details, "isIndexed", fallback: false),
            ["enforceUniqueValues"] = TryParseBoolean(operation.Details, "isUnique", fallback: false),
        };

        var columnType = ParseColumnType(operation.Details, "columnType");
        payload[GetColumnTypePayloadKey(columnType)] = BuildColumnTypePayload(columnType, operation.Details);

        if (operation.Details.TryGetValue("defaultValue", out var defaultValue) &&
            !string.IsNullOrWhiteSpace(defaultValue))
        {
            payload["defaultValue"] = new Dictionary<string, object?>
            {
                ["value"] = defaultValue,
            };
        }

        return payload;
    }

    private static Dictionary<string, object?> BuildUpdateColumnPayload(SchemaReconciliationOperation operation)
    {
        var payload = new Dictionary<string, object?>(StringComparer.OrdinalIgnoreCase);

        if (operation.Details.TryGetValue("required.to", out var requiredTo))
        {
            payload["required"] = bool.Parse(requiredTo!);
        }

        if (operation.Details.TryGetValue("isIndexed.to", out var indexedTo))
        {
            payload["indexed"] = bool.Parse(indexedTo!);
        }

        if (operation.Details.TryGetValue("isUnique.to", out var uniqueTo))
        {
            payload["enforceUniqueValues"] = bool.Parse(uniqueTo!);
        }

        if (operation.Details.TryGetValue("allowMultipleSelection.to", out var allowMultipleTo) &&
            bool.TryParse(allowMultipleTo, out var allowMultiple))
        {
            // Lookup columns use 'allowMultipleValues'; person-or-group columns use
            // 'allowMultipleSelection' — the target type decides which property applies.
            var columnType = ParseColumnType(operation.Details, "columnType");
            if (columnType == SharePointColumnType.Lookup)
            {
                payload["lookup"] = new Dictionary<string, object?>
                {
                    ["allowMultipleValues"] = allowMultiple,
                };
            }
            else
            {
                payload["personOrGroup"] = new Dictionary<string, object?>
                {
                    ["allowMultipleSelection"] = allowMultiple,
                };
            }
        }

        if (operation.Details.TryGetValue("defaultValue.to", out var defaultTo))
        {
            payload["defaultValue"] = string.IsNullOrWhiteSpace(defaultTo)
                ? null
                : new Dictionary<string, object?> { ["value"] = defaultTo };
        }

        if (operation.Details.TryGetValue("choices.to", out var choicesTo) &&
            ParseColumnType(operation.Details, "columnType") == SharePointColumnType.Choice)
        {
            // Choice drift repair (ADR-0009): PATCH the declared choice set. SharePoint
            // keeps existing item values, so this is a non-breaking update.
            payload["choice"] = new Dictionary<string, object?>
            {
                ["choices"] = string.IsNullOrEmpty(choicesTo)
                    ? Array.Empty<string>()
                    : choicesTo.Split('\u001F', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries),
            };
        }

        return payload;
    }

    private static string GetColumnTypePayloadKey(SharePointColumnType columnType)
    {
        return columnType switch
        {
            SharePointColumnType.MultilineText => "text",
            SharePointColumnType.Text => "text",
            SharePointColumnType.Choice => "choice",
            SharePointColumnType.Number => "number",
            SharePointColumnType.DateTime => "dateTime",
            SharePointColumnType.Boolean => "boolean",
            SharePointColumnType.PersonOrGroup => "personOrGroup",
            SharePointColumnType.Lookup => "lookup",
            _ => "text",
        };
    }

    private static object BuildColumnTypePayload(
        SharePointColumnType columnType,
        IReadOnlyDictionary<string, string?> details)
    {
        return columnType switch
        {
            SharePointColumnType.MultilineText => new Dictionary<string, object?>
            {
                ["allowMultipleLines"] = true,
            },
            SharePointColumnType.Text => new Dictionary<string, object?>
            {
                ["allowMultipleLines"] = false,
            },
            SharePointColumnType.Choice => new Dictionary<string, object?>
            {
                ["allowTextEntry"] = false,
                ["choices"] = ParseChoices(details),
            },
            SharePointColumnType.Number => new Dictionary<string, object?>(),
            SharePointColumnType.DateTime => new Dictionary<string, object?>
            {
                ["displayAs"] = "default",
                ["format"] = "dateTime",
            },
            SharePointColumnType.Boolean => new Dictionary<string, object?>(),
            SharePointColumnType.PersonOrGroup => new Dictionary<string, object?>
            {
                ["allowMultipleSelection"] = TryParseBoolean(details, "allowMultipleSelection", fallback: false),
                ["chooseFromType"] = "peopleAndGroups",
                ["displayAs"] = "name",
            },
            SharePointColumnType.Lookup => new Dictionary<string, object?>
            {
                ["allowMultipleValues"] = TryParseBoolean(details, "allowMultipleSelection", fallback: false),
                ["listId"] = details.GetValueOrDefault("lookupListId"),
                ["columnName"] = details.GetValueOrDefault("lookupFieldInternalName"),
            },
            _ => new Dictionary<string, object?>
            {
                ["allowMultipleLines"] = false,
            },
        };
    }

    private static IReadOnlyList<string> ParseChoices(IReadOnlyDictionary<string, string?> details)
    {
        if (!details.TryGetValue("choices", out var choices) || string.IsNullOrWhiteSpace(choices))
        {
            return Array.Empty<string>();
        }

        // The diff engine joins choices with the ASCII unit separator (choice values may
        // contain '|'), so split on the same delimiter to round-trip faithfully.
        return choices.Split('\u001F', StringSplitOptions.RemoveEmptyEntries | StringSplitOptions.TrimEntries);
    }

    private static SharePointColumnType ParseColumnType(IReadOnlyDictionary<string, string?> details, string key)
    {
        if (!details.TryGetValue(key, out var value) || string.IsNullOrWhiteSpace(value))
        {
            return SharePointColumnType.Text;
        }

        return Enum.Parse<SharePointColumnType>(value, ignoreCase: true);
    }

    private static bool TryParseBoolean(IReadOnlyDictionary<string, string?> details, string key, bool fallback)
    {
        if (!details.TryGetValue(key, out var value) || string.IsNullOrWhiteSpace(value))
        {
            return fallback;
        }

        return bool.Parse(value);
    }

    private static bool TryGetBoolean(JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var property))
        {
            return false;
        }

        return property.ValueKind switch
        {
            JsonValueKind.True => true,
            JsonValueKind.False => false,
            _ => false,
        };
    }

    private static bool HasObjectProperty(JsonElement element, string propertyName)
    {
        return element.TryGetProperty(propertyName, out var property) &&
               property.ValueKind == JsonValueKind.Object;
    }

    private static string? TryGetString(JsonElement element, string propertyName)
    {
        if (!element.TryGetProperty(propertyName, out var property))
        {
            return null;
        }

        return property.ValueKind switch
        {
            JsonValueKind.String => property.GetString(),
            JsonValueKind.Number => property.GetRawText(),
            JsonValueKind.True => bool.TrueString,
            JsonValueKind.False => bool.FalseString,
            _ => null,
        };
    }

    private static string? TryGetDefaultValue(JsonElement column)
    {
        if (!column.TryGetProperty("defaultValue", out var defaultValue) ||
            defaultValue.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        if (defaultValue.TryGetProperty("value", out var value))
        {
            return value.ValueKind == JsonValueKind.String ? value.GetString() : value.GetRawText();
        }

        return null;
    }

    private static string? TryGetFirstContentTypeId(JsonElement column)
    {
        if (!column.TryGetProperty("contentTypes", out var contentTypes) ||
            contentTypes.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        foreach (var content in contentTypes.EnumerateArray())
        {
            var value = TryGetString(content, "id");
            if (!string.IsNullOrWhiteSpace(value))
            {
                return value;
            }
        }

        return null;
    }

    private static IReadOnlyList<string>? TryGetChoices(JsonElement column)
    {
        // R2 fix (Helpdesk §c2 parity, gap 10): the LIVE Graph columns response carries the choice
        // set as a sibling "choiceChoices" array on the column; the nested "choice.choices" shape
        // is the fixture shape. Read the live shape first, fall back to the fixture shape.
        if (column.TryGetProperty("choiceChoices", out var topChoices) && topChoices.ValueKind == JsonValueKind.Array)
        {
            return ReadStringArray(topChoices);
        }

        if (!column.TryGetProperty("choice", out var choice) || choice.ValueKind != JsonValueKind.Object)
        {
            return null;
        }

        if (!choice.TryGetProperty("choices", out var choices) || choices.ValueKind != JsonValueKind.Array)
        {
            return null;
        }

        return ReadStringArray(choices);
    }

    private static IReadOnlyList<string> ReadStringArray(JsonElement array) =>
        array.EnumerateArray()
            .Select(item => item.ValueKind == JsonValueKind.String ? item.GetString() ?? string.Empty : item.GetRawText())
            .ToArray();

    private static string BuildListCacheKey(string organizationKey, string listName) =>
        $"{organizationKey}::{listName}";

    private void CacheListId(string organizationKey, string listName, string listId)
    {
        _listIdCache[BuildListCacheKey(organizationKey, listName)] = listId;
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

        // The handler seam (W-044) stands an injected HttpMessageHandler in for the named client's wire.
        // The named client is pooled by IHttpClientFactory and must NOT be disposed; the seam client is a
        // throwaway wrapper around the injected handler (disposeHandler: false keeps the handler alive for
        // the adapter's lifetime, mirroring GraphSharePointListClient).
        var httpClient = _handlerOverride is not null
            ? new HttpClient(_handlerOverride, disposeHandler: false)
            : _httpClientFactory.CreateClient("JamLabs.SharePoint.Lists.Graph");
        try
        {
            using var response = await httpClient.SendAsync(request, cancellationToken).ConfigureAwait(false);
            var payload = response.Content is null
                ? string.Empty
                : await response.Content.ReadAsStringAsync(cancellationToken).ConfigureAwait(false);
            var correlationId = TryGetCorrelationId(response);

            if (!response.IsSuccessStatusCode)
            {
                throw new HttpRequestException(
                    $"Graph request failed with {(int)response.StatusCode} ({response.ReasonPhrase}). Payload: {payload}",
                    null,
                    response.StatusCode);
            }

            return (payload, correlationId);
        }
        finally
        {
            if (_handlerOverride is not null)
            {
                httpClient.Dispose();
            }
        }
    }

    private static Uri BuildRequestUri(string baseUrl, string requestUri)
    {
        if (Uri.TryCreate(requestUri, UriKind.Absolute, out var absoluteUri))
        {
            return absoluteUri;
        }

        return new Uri(new Uri(baseUrl.TrimEnd('/') + "/"), requestUri.TrimStart('/'));
    }

    private static string? TryGetCorrelationId(HttpResponseMessage response)
    {
        if (response.Headers.TryGetValues("request-id", out var requestIds))
        {
            return requestIds.FirstOrDefault();
        }

        if (response.Headers.TryGetValues("client-request-id", out var clientRequestIds))
        {
            return clientRequestIds.FirstOrDefault();
        }

        return null;
    }

    private readonly record struct GraphContext(SharePointListOptions Options, string AccessToken);

    private sealed record GraphListSummary(string Id, string? DisplayName);
}
