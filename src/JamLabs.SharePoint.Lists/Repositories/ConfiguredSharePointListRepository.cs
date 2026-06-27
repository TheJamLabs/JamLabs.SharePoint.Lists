using Microsoft.Extensions.Logging;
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

    public ConfiguredSharePointListRepository(
        string organizationKey,
        IGraphListClient graphListClient,
        SharePointEntityMapper mapper,
        ILogger<ConfiguredSharePointListRepository<T>> logger)
    {
        OrganizationKey = organizationKey;
        _graphListClient = graphListClient;
        _mapper = mapper;
        _logger = logger;
    }

    public string OrganizationKey { get; }

    public async Task<IReadOnlyList<T>> GetAllAsync(CancellationToken cancellationToken)
    {
        var documents = await _graphListClient.GetItemsAsync(cancellationToken).ConfigureAwait(false);
        var items = documents.Select(_mapper.FromDocument<T>).ToArray();
        _logger.LogDebug(
            "Loaded {Count} SharePoint list item(s) for {ModelType} in organization {OrganizationKey}.",
            items.Length,
            typeof(T).Name,
            OrganizationKey);
        return items;
    }

    public async Task<T> UpsertAsync(T item, CancellationToken cancellationToken)
    {
        var document = _mapper.ToDocument(item);
        var stored = await _graphListClient.UpsertAsync(document, cancellationToken).ConfigureAwait(false);
        _logger.LogDebug(
            "Upserted SharePoint list item for {ModelType} in organization {OrganizationKey}.",
            typeof(T).Name,
            OrganizationKey);
        return _mapper.FromDocument<T>(stored);
    }

    public async Task DeleteAsync(T item, CancellationToken cancellationToken)
    {
        var document = _mapper.ToDocument(item);
        if (string.IsNullOrWhiteSpace(document.ItemId))
        {
            throw new InvalidOperationException(
                $"Cannot delete '{typeof(T).Name}' because no [SharePointItemId] value is populated.");
        }

        await _graphListClient.DeleteAsync(document.ItemId, cancellationToken).ConfigureAwait(false);
        _logger.LogDebug(
            "Deleted SharePoint list item {ItemId} for {ModelType} in organization {OrganizationKey}.",
            document.ItemId,
            typeof(T).Name,
            OrganizationKey);
    }
}
