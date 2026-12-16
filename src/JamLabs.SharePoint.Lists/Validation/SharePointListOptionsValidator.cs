using Microsoft.Extensions.Options;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Validation;

public sealed class SharePointListOptionsValidator : IValidateOptions<SharePointListOptions>
{
    public ValidateOptionsResult Validate(string? name, SharePointListOptions options)
    {
        var failures = new List<string>();

        // External-token mode (ADR-0009, R7): tokens are supplied externally, so the
        // app-credential fields are waived; resource-addressing fields still apply.
        if (options.TokensSuppliedExternally)
        {
            if (string.IsNullOrWhiteSpace(options.SiteId))
            {
                failures.Add("SiteId is required.");
            }

            if (string.IsNullOrWhiteSpace(options.ListId))
            {
                failures.Add("ListId is required.");
            }

            if (options.ExpirationWarningDays <= 0)
            {
                failures.Add("ExpirationWarningDays must be greater than zero.");
            }

            if (!Uri.TryCreate(options.BaseUrl, UriKind.Absolute, out _))
            {
                failures.Add("BaseUrl must be an absolute URI.");
            }

            if (string.IsNullOrWhiteSpace(options.Scope))
            {
                failures.Add("Scope is required.");
            }

            return failures.Count == 0
                ? ValidateOptionsResult.Success
                : ValidateOptionsResult.Fail(failures);
        }

        if (string.IsNullOrWhiteSpace(options.TenantId))
        {
            failures.Add("TenantId is required.");
        }

        if (string.IsNullOrWhiteSpace(options.ClientId))
        {
            failures.Add("ClientId is required.");
        }

        if (string.IsNullOrWhiteSpace(options.SiteId))
        {
            failures.Add("SiteId is required.");
        }

        if (string.IsNullOrWhiteSpace(options.ListId))
        {
            failures.Add("ListId is required.");
        }

        var hasSecret = !string.IsNullOrWhiteSpace(options.ClientSecret);
        var hasStoreCertificate = !string.IsNullOrWhiteSpace(options.CertificateThumbprint);
        var hasPemPath = !string.IsNullOrWhiteSpace(options.CertificatePath);
        var hasPemBase64 = !string.IsNullOrWhiteSpace(options.CertificateBase64);
        var hasPem = hasPemPath || hasPemBase64;
        var hasCertificate = hasStoreCertificate || hasPem;
        var hasManagedIdentity = options.UseManagedIdentity;
        var credentialModeCount = (hasSecret ? 1 : 0) + (hasCertificate ? 1 : 0) + (hasManagedIdentity ? 1 : 0);

        // One message for all multi-source configurations (two or three sources set);
        // the message names the candidates, which subsumes the pair-specific warnings.
        if (credentialModeCount != 1)
        {
            failures.Add("Configure exactly one credential source: ClientSecret, CertificateThumbprint, CertificatePath, CertificateBase64, or UseManagedIdentity.");
        }

        // Ambiguous PEM configuration (ADR-0009, R5): both PEM inputs set at once.
        if (hasPemPath && hasPemBase64)
        {
            failures.Add("CertificatePath and CertificateBase64 are mutually exclusive; configure one PEM certificate source.");
        }

        if (options.ExpirationWarningDays <= 0)
        {
            failures.Add("ExpirationWarningDays must be greater than zero.");
        }

        if (!Uri.TryCreate(options.BaseUrl, UriKind.Absolute, out _))
        {
            failures.Add("BaseUrl must be an absolute URI.");
        }

        if (string.IsNullOrWhiteSpace(options.Scope))
        {
            failures.Add("Scope is required.");
        }

        return failures.Count == 0
            ? ValidateOptionsResult.Success
            : ValidateOptionsResult.Fail(failures);
    }
}
