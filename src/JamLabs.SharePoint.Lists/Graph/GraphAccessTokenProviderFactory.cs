using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Graph;

public sealed class GraphAccessTokenProviderFactory : IGraphAccessTokenProviderFactory
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;

    public GraphAccessTokenProviderFactory(ISharePointConfigurationRegistry configurationRegistry)
    {
        _configurationRegistry = configurationRegistry;
    }

    public IGraphAccessTokenProvider Create(string organizationKey)
    {
        var options = _configurationRegistry.Get(organizationKey);
        return new GraphAccessTokenProvider(options);
    }
}
