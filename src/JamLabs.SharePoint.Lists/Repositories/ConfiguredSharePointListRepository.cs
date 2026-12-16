using System.Diagnostics;
using Microsoft.Extensions.Logging;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Sync;

namespace JamLabs.SharePoint.Lists.Repositories;

public sealed class ConfiguredSharePointListRepository<T> : ISyncEndpoint<T>
    where T : class, new()
{
    private readonly IGraphListClient _graphListClient;
    private readonly ILogger<ConfiguredSharePointListRepository<T>> _logger;
    private readonly SharePointEntityMapper _mapper;
    private readonly IDiagnosticsEmitter _diagnosticsEmitter;

    public ConfiguredSharePointListRepository(
        string organizationKey,
        string listId,
        IGraphListClient graphListClient,
        SharePointEntityMapper mapper,
        IDiagnosticsEmitter diagnosticsEmitter,
        ILogger<ConfiguredSharePointListRepository<T>> logger)
    {
        OrganizationKey = organizationKey;
        ListId = listId;
        _graphListClient = graphListClient;
        _mapper = mapper;
        _diagnosticsEmitter = diagnosticsEmitter;
        _logger = logger;
    }

    public string OrganizationKey { get; }

    public string ListId { get; }

    public async Task<IReadOnlyList<T>> GetAllAsync(CancellationToken cancellationToken)
    {
        return await GetAllAsync(query: null, cancellationToken).ConfigureAwait(false);
    }

    public async Task<IReadOnlyList<T>> GetAllAsync(GraphItemQueryOptions? query, CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();
        try
        {
            var documents = query is null
                ? await _graphListClient.GetItemsAsync(cancellationToken).ConfigureAwait(false)
                : await _graphListClient.GetItemsAsync(query, cancellationToken).ConfigureAwait(false);
            var items = documents.Select(_mapper.FromDocument<T>).ToArray();
            _logger.LogDebug(
                "Loaded {Count} SharePoint list item(s) for {ModelType} in organization {OrganizationKey}.",
                items.Length,
                typeof(T).Name,
                OrganizationKey);
            await EmitDiagnosticsAsync(
                "repository.get-all",
                DiagnosticsSeverity.Info,
                $"Loaded {items.Length} item(s).",
                null,
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
            return items;
        }
        catch (HttpRequestException ex)
        {
            await EmitDiagnosticsAsync(
                "repository.get-all",
                DiagnosticsSeverity.Error,
                ex.Message,
                FrameworkErrorClassifier.Classify(ex),
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
            throw;
        }
    }

    public async Task<T> GetItemAsync(string itemId, CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();
        try
        {
            var document = await _graphListClient.GetItemAsync(itemId, cancellationToken).ConfigureAwait(false);
            var item = _mapper.FromDocument<T>(document);
            _logger.LogDebug(
                "Loaded SharePoint list item {ItemId} for {ModelType} in organization {OrganizationKey}.",
                itemId,
                typeof(T).Name,
                OrganizationKey);
            await EmitDiagnosticsAsync(
                "repository.get-item",
                DiagnosticsSeverity.Info,
                $"Loaded item '{itemId}'.",
                null,
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
            return item;
        }
        catch (HttpRequestException ex)
        {
            await EmitDiagnosticsAsync(
                "repository.get-item",
                DiagnosticsSeverity.Error,
                ex.Message,
                FrameworkErrorClassifier.Classify(ex),
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
            throw;
        }
    }

    public async Task<T> UpsertAsync(T item, CancellationToken cancellationToken)
    {
        return await UpsertAsync(item, changedFieldNames: null, cancellationToken).ConfigureAwait(false);
    }

    public async Task<T> UpsertAsync(T item, IReadOnlyCollection<string>? changedFieldNames, CancellationToken cancellationToken)
    {
        return await UpsertCoreAsync(item, changedFieldNames, cancellationToken).ConfigureAwait(false);
    }

    private async Task<T> UpsertCoreAsync(
        T item,
        IReadOnlyCollection<string>? changedFieldNames,
        CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();
        try
        {
            var document = changedFieldNames is null
                ? _mapper.ToDocument(item)
                : _mapper.ToDocument(item, changedFieldNames);
            var stored = await _graphListClient.UpsertAsync(document, cancellationToken).ConfigureAwait(false);
            _logger.LogDebug(
                "Upserted SharePoint list item for {ModelType} in organization {OrganizationKey}.",
                typeof(T).Name,
                OrganizationKey);
            await EmitDiagnosticsAsync(
                "repository.upsert",
                DiagnosticsSeverity.Info,
                "Upsert completed.",
                null,
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
            return _mapper.FromDocument<T>(stored);
        }
        catch (HttpRequestException ex)
        {
            await EmitDiagnosticsAsync(
                "repository.upsert",
                DiagnosticsSeverity.Error,
                ex.Message,
                FrameworkErrorClassifier.Classify(ex),
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
            throw;
        }
    }

    public async Task DeleteAsync(T item, CancellationToken cancellationToken)
    {
        var start = Stopwatch.GetTimestamp();
        var document = _mapper.ToDocument(item);
        if (string.IsNullOrWhiteSpace(document.ItemId))
        {
            throw new InvalidOperationException(
                $"Cannot delete '{typeof(T).Name}' because no [SharePointItemId] value is populated.");
        }

        try
        {
            await _graphListClient.DeleteAsync(document.ItemId, cancellationToken).ConfigureAwait(false);
            _logger.LogDebug(
                "Deleted SharePoint list item {ItemId} for {ModelType} in organization {OrganizationKey}.",
                document.ItemId,
                typeof(T).Name,
                OrganizationKey);
            await EmitDiagnosticsAsync(
                "repository.delete",
                DiagnosticsSeverity.Info,
                $"Deleted item '{document.ItemId}'.",
                null,
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
        }
        catch (HttpRequestException ex)
        {
            await EmitDiagnosticsAsync(
                "repository.delete",
                DiagnosticsSeverity.Error,
                ex.Message,
                FrameworkErrorClassifier.Classify(ex),
                Stopwatch.GetElapsedTime(start),
                cancellationToken).ConfigureAwait(false);
            throw;
        }
    }

    private ValueTask EmitDiagnosticsAsync(
        string operationName,
        DiagnosticsSeverity severity,
        string message,
        FrameworkErrorCategory? errorCategory,
        TimeSpan duration,
        CancellationToken cancellationToken)
    {
        return _diagnosticsEmitter.EmitAsync(
            new DiagnosticsEvent(
                operationName,
                OrganizationKey,
                SiteId: null,
                ListId,
                typeof(T).Name,
                duration,
                severity,
                message,
                errorCategory),
            cancellationToken);
    }
}
