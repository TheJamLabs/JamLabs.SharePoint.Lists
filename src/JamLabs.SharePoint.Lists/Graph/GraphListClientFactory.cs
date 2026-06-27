using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Graph;

public sealed class GraphListClientFactory : IGraphListClientFactory
{
    private const string HttpClientName = "JamLabs.SharePoint.Lists.Graph";
    private readonly IGraphAccessTokenProviderFactory _accessTokenProviderFactory;
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IHttpClientFactory _httpClientFactory;

    public GraphListClientFactory(
        IHttpClientFactory httpClientFactory,
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphAccessTokenProviderFactory accessTokenProviderFactory)
    {
        _httpClientFactory = httpClientFactory;
        _configurationRegistry = configurationRegistry;
        _accessTokenProviderFactory = accessTokenProviderFactory;
    }

    public IGraphListClient Create(string organizationKey)
    {
        var options = _configurationRegistry.Get(organizationKey);
        var accessTokenProvider = _accessTokenProviderFactory.Create(organizationKey);
        var httpClient = _httpClientFactory.CreateClient(HttpClientName);
        return new GraphSharePointListClient(httpClient, options, accessTokenProvider);
    }
}
