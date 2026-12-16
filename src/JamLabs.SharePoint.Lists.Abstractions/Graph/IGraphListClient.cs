namespace JamLabs.SharePoint.Lists.Graph;

/// <summary>
/// The framework's Graph list-item contract (ADR-0009). Lives in Abstractions so consumers
/// (Helpdesk.Data) can depend on the contract without the implementation project.
/// <para>
/// Wire-error contract (Helpdesk §c2 parity): 429 surfaces as <see cref="GraphThrottledException"/>
/// carrying the parsed <c>Retry-After</c>; 412 on an If-Match write surfaces as
/// <see cref="GraphConflictException"/>; a point-read 404 surfaces as <see cref="GraphItemNotFoundException"/>.
/// All three derive from <see cref="HttpRequestException"/>, so consumers that only catch the base
/// type keep working.
/// </para>
/// </summary>
public interface IGraphListClient
{
    Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(CancellationToken cancellationToken);

    Task<IReadOnlyList<SharePointListItemDocument>> GetItemsAsync(GraphItemQueryOptions query, CancellationToken cancellationToken);

    /// <summary>
    /// One page of a list read: when <see cref="GraphItemQueryOptions.FollowAllPages"/> is false,
    /// returns the page plus the <c>@odata.nextLink</c> verbatim as a resumable cursor; when true,
    /// returns every page and a null cursor.
    /// </summary>
    Task<GraphListPage> ReadPageAsync(
        GraphItemQueryOptions query,
        CancellationToken cancellationToken,
        string? listIdOverride = null);

    Task<SharePointListItemDocument> GetItemAsync(
        string itemId,
        CancellationToken cancellationToken,
        string? listIdOverride = null);

    Task<SharePointListItemDocument> UpsertAsync(
        SharePointListItemDocument item,
        CancellationToken cancellationToken,
        string? listIdOverride = null);

    Task DeleteAsync(string itemId, CancellationToken cancellationToken);
}
