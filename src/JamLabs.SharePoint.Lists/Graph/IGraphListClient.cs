using JamLabs.SharePoint.Lists.Mapping;

namespace JamLabs.SharePoint.Lists.Graph;

public interface IGraphListClient
{
    Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(CancellationToken cancellationToken);

    Task<SharePointListItemDocument> UpsertAsync(SharePointListItemDocument item, CancellationToken cancellationToken);

    Task DeleteAsync(string itemId, CancellationToken cancellationToken);
}
