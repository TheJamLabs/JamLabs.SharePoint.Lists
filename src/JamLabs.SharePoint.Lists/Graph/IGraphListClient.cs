using JamLabs.SharePoint.Lists.Mapping;

namespace JamLabs.SharePoint.Lists.Graph;

public interface IGraphListClient
{
    Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(CancellationToken cancellationToken);

    Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(GraphItemQueryOptions query, CancellationToken cancellationToken);

    Task<SharePointListItemDocument> GetItemAsync(string itemId, CancellationToken cancellationToken);

    Task<SharePointListItemDocument> UpsertAsync(SharePointListItemDocument item, CancellationToken cancellationToken);

    Task DeleteAsync(string itemId, CancellationToken cancellationToken);
}
