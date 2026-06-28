using System.ComponentModel.DataAnnotations;
using System.Security.Cryptography.X509Certificates;

namespace JamLabs.SharePoint.Lists.Options;

public sealed class SharePointListOptions
{
    [Required]
    public string TenantId { get; set; } = string.Empty;

    [Required]
    public string ClientId { get; set; } = string.Empty;

    [Required]
    public string SiteId { get; set; } = string.Empty;

    [Required]
    public string ListId { get; set; } = string.Empty;

    public string? ClientSecret { get; set; }

    public DateTimeOffset? ClientSecretExpiresOn { get; set; }

    public string? CertificateThumbprint { get; set; }

    public bool UseManagedIdentity { get; set; }

    public string? ManagedIdentityClientId { get; set; }

    public StoreName CertificateStoreName { get; set; } = StoreName.My;

    public StoreLocation CertificateStoreLocation { get; set; } = StoreLocation.CurrentUser;

    public int ExpirationWarningDays { get; set; } = 30;

    public string BaseUrl { get; set; } = "https://graph.microsoft.com/v1.0";

    public string Scope { get; set; } = "https://graph.microsoft.com/.default";
}
