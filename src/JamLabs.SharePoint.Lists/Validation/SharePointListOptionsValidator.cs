using Microsoft.Extensions.Options;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Validation;

public sealed class SharePointListOptionsValidator : IValidateOptions<SharePointListOptions>
{
    public ValidateOptionsResult Validate(string? name, SharePointListOptions options)
    {
        var failures = new List<string>();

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
        var hasCertificate = !string.IsNullOrWhiteSpace(options.CertificateThumbprint);
        var hasManagedIdentity = options.UseManagedIdentity;
        var credentialModeCount = (hasSecret ? 1 : 0) + (hasCertificate ? 1 : 0) + (hasManagedIdentity ? 1 : 0);

        if (credentialModeCount != 1)
        {
            failures.Add("Configure exactly one credential source: ClientSecret, CertificateThumbprint, or UseManagedIdentity.");
        }

        if (hasManagedIdentity && !string.IsNullOrWhiteSpace(options.ClientSecret))
        {
            failures.Add("UseManagedIdentity cannot be combined with ClientSecret.");
        }

        if (hasManagedIdentity && !string.IsNullOrWhiteSpace(options.CertificateThumbprint))
        {
            failures.Add("UseManagedIdentity cannot be combined with CertificateThumbprint.");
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
