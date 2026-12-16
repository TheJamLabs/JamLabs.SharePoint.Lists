using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Graph;

/// <summary>
/// Bridges an externally supplied token provider (ADR-0009, R7). Used by
/// <c>UseExternalGraphAccessTokenProvider</c>: the framework builds no credential from
/// the options and delegates token acquisition to the supplied provider.
/// </summary>
public sealed class ExternalGraphAccessTokenProvider : IGraphAccessTokenProvider
{
    private readonly SharePointListOptions _options;
    private readonly IGraphAccessTokenProvider _inner;

    public ExternalGraphAccessTokenProvider(SharePointListOptions options, IGraphAccessTokenProvider inner)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
        _inner = inner ?? throw new ArgumentNullException(nameof(inner));

        if (!options.TokensSuppliedExternally)
        {
            throw new ArgumentException(
                "SharePointListOptions.TokensSuppliedExternally must be true to use ExternalGraphAccessTokenProvider.",
                nameof(options));
        }
    }

    public SharePointListOptions Options => _options;

    public Task<string> GetAccessTokenAsync(CancellationToken cancellationToken) =>
        _inner.GetAccessTokenAsync(cancellationToken);
}