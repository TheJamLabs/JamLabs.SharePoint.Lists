namespace JamLabs.SharePoint.Lists.Graph;

public interface IGraphAccessTokenProviderFactory
{
    IGraphAccessTokenProvider Create(string organizationKey);
}
