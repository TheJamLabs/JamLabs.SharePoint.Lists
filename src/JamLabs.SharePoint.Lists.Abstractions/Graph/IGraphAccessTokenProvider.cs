namespace JamLabs.SharePoint.Lists.Graph;

public interface IGraphAccessTokenProvider
{
    Task<string> GetAccessTokenAsync(CancellationToken cancellationToken);
}
