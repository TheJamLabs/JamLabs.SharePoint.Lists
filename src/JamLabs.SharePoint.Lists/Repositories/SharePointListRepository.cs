using Microsoft.Extensions.Logging;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Sync;

namespace JamLabs.SharePoint.Lists.Repositories;

public class SharePointListRepository<T> : ISyncEndpoint<T>
    where T : class, new()
{
    private readonly ConfiguredSharePointListRepository<T> _innerRepository;

    public SharePointListRepository(
        ISharePointListRepositoryFactory repositoryFactory,
        ILogger<SharePointListRepository<T>> logger)
    {
        ArgumentNullException.ThrowIfNull(repositoryFactory);
        ArgumentNullException.ThrowIfNull(logger);

        _innerRepository = repositoryFactory.CreateDefault<T>();
        logger.LogDebug(
            "Resolved default SharePoint list repository for {ModelType} in organization {OrganizationKey}.",
            typeof(T).Name,
            _innerRepository.OrganizationKey);
    }

    public string OrganizationKey => _innerRepository.OrganizationKey;

    public async Task<IReadOnlyList<T>> GetAllAsync(CancellationToken cancellationToken)
    {
        return await _innerRepository.GetAllAsync(cancellationToken).ConfigureAwait(false);
    }

    public async Task<T> UpsertAsync(T item, CancellationToken cancellationToken)
    {
        return await _innerRepository.UpsertAsync(item, cancellationToken).ConfigureAwait(false);
    }

    public async Task DeleteAsync(T item, CancellationToken cancellationToken)
    {
        await _innerRepository.DeleteAsync(item, cancellationToken).ConfigureAwait(false);
    }
}
