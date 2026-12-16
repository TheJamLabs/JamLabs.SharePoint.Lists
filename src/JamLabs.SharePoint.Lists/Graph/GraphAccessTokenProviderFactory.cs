using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Graph;

public sealed class GraphAccessTokenProviderFactory : IGraphAccessTokenProviderFactory
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly Func<string, IGraphAccessTokenProvider>? _externalProviderFactory;

    public GraphAccessTokenProviderFactory(ISharePointConfigurationRegistry configurationRegistry)
        : this(configurationRegistry, externalProviderFactory: null)
    {
    }

    public GraphAccessTokenProviderFactory(
        ISharePointConfigurationRegistry configurationRegistry,
        Func<string, IGraphAccessTokenProvider>? externalProviderFactory)
    {
        _configurationRegistry = configurationRegistry;
        _externalProviderFactory = externalProviderFactory;
    }

    public IGraphAccessTokenProvider Create(string organizationKey)
    {
        var options = _configurationRegistry.Get(organizationKey);
        if (options.TokensSuppliedExternally)
        {
            if (_externalProviderFactory is null)
            {
                throw new InvalidOperationException(
                    "TokensSuppliedExternally is set for organization '" + organizationKey +
                    "' but no external token provider is registered. " +
                    "Call services.UseExternalGraphAccessTokenProvider(...) during service registration.");
            }

            return new ExternalGraphAccessTokenProvider(options, _externalProviderFactory(organizationKey));
        }

        return new GraphAccessTokenProvider(options);
    }
}
