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

    /// <summary>Filesystem path to a PEM certificate (private key + certificate). ADR-0009.</summary>
    public string? CertificatePath { get; set; }

    /// <summary>Base64-encoded PEM certificate content (Key Vault export path). Takes precedence over <see cref="CertificatePath"/> when both are set.</summary>
    public string? CertificateBase64 { get; set; }

    /// <summary>Optional password protecting the PEM private key.</summary>
    public string? CertificatePassword { get; set; }

    public bool UseManagedIdentity { get; set; }

    public string? ManagedIdentityClientId { get; set; }

    /// <summary>
    /// When true, access tokens are supplied externally (for example via
    /// <c>UseExternalGraphAccessTokenProvider</c>) and the options validator waives
    /// TenantId/ClientId and the credential-mode-count check (ADR-0009, R7).
    /// </summary>
    public bool TokensSuppliedExternally { get; set; }

    public StoreName CertificateStoreName { get; set; } = StoreName.My;

    public StoreLocation CertificateStoreLocation { get; set; } = StoreLocation.CurrentUser;

    public int ExpirationWarningDays { get; set; } = 30;

    public string BaseUrl { get; set; } = "https://graph.microsoft.com/v1.0";

    public string Scope { get; set; } = "https://graph.microsoft.com/.default";
}
