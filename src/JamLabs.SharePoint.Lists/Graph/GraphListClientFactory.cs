using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Diagnostics;

namespace JamLabs.SharePoint.Lists.Graph;

public sealed class GraphListClientFactory : IGraphListClientFactory
{
    private const string HttpClientName = "JamLabs.SharePoint.Lists.Graph";
    private readonly IGraphAccessTokenProviderFactory _accessTokenProviderFactory;
    private readonly ISharePointConfigurationRegistry _configurationRegistry;
    private readonly IHttpClientFactory _httpClientFactory;
    private readonly IMetricsEmitter _metricsEmitter;

    public GraphListClientFactory(
        IHttpClientFactory httpClientFactory,
        ISharePointConfigurationRegistry configurationRegistry,
        IGraphAccessTokenProviderFactory accessTokenProviderFactory,
        IMetricsEmitter metricsEmitter)
    {
        _httpClientFactory = httpClientFactory;
        _configurationRegistry = configurationRegistry;
        _accessTokenProviderFactory = accessTokenProviderFactory;
        _metricsEmitter = metricsEmitter;
    }

    public IGraphListClient Create(string organizationKey, string? listIdOverride = null)
    {
        var options = CreateOptionsSnapshot(_configurationRegistry.Get(organizationKey), listIdOverride);
        var accessTokenProvider = _accessTokenProviderFactory.Create(organizationKey);
        var httpClient = _httpClientFactory.CreateClient(HttpClientName);
        return new GraphSharePointListClient(httpClient, options, organizationKey, accessTokenProvider, _metricsEmitter);
    }

    private static SharePointListOptions CreateOptionsSnapshot(SharePointListOptions source, string? listIdOverride)
    {
        return new SharePointListOptions
        {
            TenantId = source.TenantId,
            ClientId = source.ClientId,
            SiteId = source.SiteId,
            ListId = string.IsNullOrWhiteSpace(listIdOverride) ? source.ListId : listIdOverride,
            ClientSecret = source.ClientSecret,
            ClientSecretExpiresOn = source.ClientSecretExpiresOn,
            CertificateThumbprint = source.CertificateThumbprint,
            CertificatePath = source.CertificatePath,
            CertificateBase64 = source.CertificateBase64,
            CertificatePassword = source.CertificatePassword,
            UseManagedIdentity = source.UseManagedIdentity,
            ManagedIdentityClientId = source.ManagedIdentityClientId,
            TokensSuppliedExternally = source.TokensSuppliedExternally,
            CertificateStoreName = source.CertificateStoreName,
            CertificateStoreLocation = source.CertificateStoreLocation,
            ExpirationWarningDays = source.ExpirationWarningDays,
            BaseUrl = source.BaseUrl,
            Scope = source.Scope,
        };
    }
}
