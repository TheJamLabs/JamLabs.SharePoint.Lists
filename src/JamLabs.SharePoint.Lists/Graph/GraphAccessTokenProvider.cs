using System.Security.Cryptography.X509Certificates;
using Azure.Core;
using Azure.Identity;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Graph;

public sealed class GraphAccessTokenProvider : IGraphAccessTokenProvider
{
    private readonly Lazy<TokenCredential> _credentialFactory;
    private readonly SharePointListOptions _options;

    public GraphAccessTokenProvider(SharePointListOptions options)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _credentialFactory = new Lazy<TokenCredential>(CreateCredential);
    }

    public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
    {
        var token = await _credentialFactory.Value.GetTokenAsync(
            new TokenRequestContext(new[] { _options.Scope }),
            cancellationToken).ConfigureAwait(false);

        return token.Token;
    }

    private TokenCredential CreateCredential()
    {
        if (_options.UseManagedIdentity)
        {
            return string.IsNullOrWhiteSpace(_options.ManagedIdentityClientId)
                ? new ManagedIdentityCredential(ManagedIdentityId.SystemAssigned)
                : new ManagedIdentityCredential(ManagedIdentityId.FromUserAssignedClientId(_options.ManagedIdentityClientId));
        }

        if (!string.IsNullOrWhiteSpace(_options.ClientSecret))
        {
            return new ClientSecretCredential(_options.TenantId, _options.ClientId, _options.ClientSecret);
        }

        using var store = new X509Store(_options.CertificateStoreName, _options.CertificateStoreLocation);
        store.Open(OpenFlags.ReadOnly);
        var certificates = store.Certificates.Find(X509FindType.FindByThumbprint, _options.CertificateThumbprint!, validOnly: false);
        if (certificates.Count == 0)
        {
            throw new InvalidOperationException(
                $"Certificate '{_options.CertificateThumbprint}' was not found in {_options.CertificateStoreLocation}\\{_options.CertificateStoreName}.");
        }

        return new ClientCertificateCredential(_options.TenantId, _options.ClientId, certificates[0]);
    }
}
