using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Azure.Core;
using Azure.Identity;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Graph;

public sealed class GraphAccessTokenProvider : IGraphAccessTokenProvider
{
    private readonly Lazy<TokenCredential> _credentialFactory;
    private readonly SharePointListOptions _options;
    private readonly IGraphAccessTokenProvider? _externalProvider;

    public GraphAccessTokenProvider(SharePointListOptions options)
        : this(options, externalProvider: null)
    {
    }

    /// <summary>
    /// When <paramref name="externalProvider"/> is supplied (via
    /// <c>UseExternalGraphAccessTokenProvider</c>), it is used instead of building a
    /// credential from the options (ADR-0009, R7).
    /// </summary>
    public GraphAccessTokenProvider(SharePointListOptions options, IGraphAccessTokenProvider? externalProvider)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _externalProvider = externalProvider;
        _credentialFactory = new Lazy<TokenCredential>(CreateCredential);
    }

    public async Task<string> GetAccessTokenAsync(CancellationToken cancellationToken)
    {
        if (_externalProvider is not null)
        {
            return await _externalProvider.GetAccessTokenAsync(cancellationToken).ConfigureAwait(false);
        }

        var token = await _credentialFactory.Value.GetTokenAsync(
            new TokenRequestContext(new[] { _options.Scope }),
            cancellationToken).ConfigureAwait(false);

        return token.Token;
    }

    private TokenCredential CreateCredential()
    {
        if (_options.TokensSuppliedExternally && _externalProvider is null)
        {
            throw new InvalidOperationException(
                "TokensSuppliedExternally is set but no external token provider is registered. " +
                "Call services.UseExternalGraphAccessTokenProvider(...) during service registration.");
        }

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

        // PEM certificate (ADR-0009, R5): base64 preferred over path; both together is
        // ambiguous (the validator rejects it, this guard covers direct construction).
        if (!string.IsNullOrWhiteSpace(_options.CertificateBase64) && !string.IsNullOrWhiteSpace(_options.CertificatePath))
        {
            throw new InvalidOperationException(
                "CertificatePath and CertificateBase64 are mutually exclusive; configure one PEM certificate source.");
        }

        if (!string.IsNullOrWhiteSpace(_options.CertificateBase64))
        {
            return new ClientCertificateCredential(
                _options.TenantId,
                _options.ClientId,
                ParsePemCertificate(
                    Convert.FromBase64String(_options.CertificateBase64),
                    "CertificateBase64"));
        }

        if (!string.IsNullOrWhiteSpace(_options.CertificatePath))
        {
            if (!File.Exists(_options.CertificatePath))
            {
                throw new InvalidOperationException($"Certificate file '{_options.CertificatePath}' was not found.");
            }

            return new ClientCertificateCredential(
                _options.TenantId,
                _options.ClientId,
                ParsePemCertificate(File.ReadAllBytes(_options.CertificatePath), "CertificatePath"));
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

    private X509Certificate2 ParsePemCertificate(byte[] pemBytes, string sourceName)
    {
        var pemText = Encoding.UTF8.GetString(pemBytes);
        try
        {
            return string.IsNullOrWhiteSpace(_options.CertificatePassword)
                ? X509Certificate2.CreateFromPem(pemText)
                : X509Certificate2.CreateFromEncryptedPem(pemText, _options.CertificatePassword, _options.CertificatePassword);
        }
        catch (Exception ex) when (ex is CryptographicException or FormatException or ArgumentException)
        {
            throw new InvalidOperationException(
                $"The PEM certificate supplied via {sourceName} could not be parsed. Verify the PEM content (and password, if set).",
                ex);
        }
    }
}
