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

        if (hasSecret == hasCertificate)
        {
            failures.Add("Configure exactly one credential source: ClientSecret or CertificateThumbprint.");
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
