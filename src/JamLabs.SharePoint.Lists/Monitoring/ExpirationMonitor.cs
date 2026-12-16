using System.Security.Cryptography.X509Certificates;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Monitoring;

public enum ExpirationAlertSeverity
{
    Info,
    Warning,
    Error,
}

public sealed record ExpirationAlert(ExpirationAlertSeverity Severity, string Code, string Message, DateTimeOffset? ExpiresOn);

public sealed class ExpirationMonitor
{
    private readonly ISharePointConfigurationRegistry _configurationRegistry;

    public ExpirationMonitor(ISharePointConfigurationRegistry configurationRegistry)
    {
        _configurationRegistry = configurationRegistry;
    }

    public IReadOnlyList<ExpirationAlert> GetAlerts(string organizationKey, DateTimeOffset? now = null)
    {
        var options = _configurationRegistry.Get(organizationKey);
        return GetAlerts(options, now);
    }

    public IReadOnlyDictionary<string, IReadOnlyList<ExpirationAlert>> GetAllAlerts(DateTimeOffset? now = null)
    {
        return _configurationRegistry.GetAll()
            .ToDictionary(
                pair => pair.Key,
                pair => (IReadOnlyList<ExpirationAlert>)GetAlerts(pair.Value, now),
                StringComparer.OrdinalIgnoreCase);
    }

    private static IReadOnlyList<ExpirationAlert> GetAlerts(SharePointListOptions options, DateTimeOffset? now)
    {
        var alerts = new List<ExpirationAlert>();
        var current = now ?? DateTimeOffset.UtcNow;

        if (options.UseManagedIdentity)
        {
            alerts.Add(new ExpirationAlert(
                ExpirationAlertSeverity.Info,
                "managed-identity-enabled",
                "Managed identity is configured; monitor host identity health and role assignments.",
                null));
        }

        if (options.ClientSecretExpiresOn.HasValue)
        {
            AddExpiryAlert(alerts, current, options.ClientSecretExpiresOn.Value, options.ExpirationWarningDays, "client-secret", "Client secret");
        }

        // PEM certificate (ADR-0009, R5): base64 preferred over path; parse failures are
        // reported as alerts, never crash the monitoring pass.
        if (!string.IsNullOrWhiteSpace(options.CertificateBase64) || !string.IsNullOrWhiteSpace(options.CertificatePath))
        {
            try
            {
                var certificate = LoadPemCertificate(options);
                if (certificate is null)
                {
                    alerts.Add(new ExpirationAlert(
                        ExpirationAlertSeverity.Error,
                        "certificate-pem-unreadable",
                        "The configured PEM certificate could not be loaded.",
                        null));
                }
                else
                {
                    AddExpiryAlert(alerts, current, certificate.NotAfter, options.ExpirationWarningDays, "certificate-pem", "PEM client certificate");
                }
            }
            catch (Exception ex)
            {
                alerts.Add(new ExpirationAlert(
                    ExpirationAlertSeverity.Error,
                    "certificate-pem-unreadable",
                    $"The configured PEM certificate could not be parsed: {ex.Message}",
                    null));
            }
        }

        if (!string.IsNullOrWhiteSpace(options.CertificateThumbprint))
        {
            try
            {
                var certificate = FindCertificate(options, options.CertificateThumbprint);
                if (certificate is null)
                {
                    alerts.Add(new ExpirationAlert(
                        ExpirationAlertSeverity.Error,
                        "certificate-missing",
                        $"Certificate '{options.CertificateThumbprint}' was not found in {options.CertificateStoreLocation}\\{options.CertificateStoreName}.",
                        null));
                }
                else
                {
                    AddExpiryAlert(alerts, current, certificate.NotAfter, options.ExpirationWarningDays, "certificate", "Client certificate");
                }
            }
            catch (Exception ex)
            {
                // Store access can fail (permissions, missing store location); report it
                // as an alert instead of crashing the whole monitoring pass.
                alerts.Add(new ExpirationAlert(
                    ExpirationAlertSeverity.Error,
                    "certificate-store-unreadable",
                    $"Certificate store '{options.CertificateStoreName}\\{options.CertificateStoreLocation}' could not be opened: {ex.Message}",
                    null));
            }
        }

        return alerts;
    }

    private static void AddExpiryAlert(
        ICollection<ExpirationAlert> alerts,
        DateTimeOffset now,
        DateTimeOffset expiresOn,
        int expirationWarningDays,
        string codePrefix,
        string label)
    {
        var remaining = expiresOn - now;

        if (remaining <= TimeSpan.Zero)
        {
            alerts.Add(new ExpirationAlert(
                ExpirationAlertSeverity.Error,
                $"{codePrefix}-expired",
                $"{label} expired on {expiresOn:O}.",
                expiresOn));
            return;
        }

        if (remaining.TotalDays <= expirationWarningDays)
        {
            alerts.Add(new ExpirationAlert(
                ExpirationAlertSeverity.Warning,
                $"{codePrefix}-expiring",
                $"{label} expires in {Math.Ceiling(remaining.TotalDays)} day(s).",
                expiresOn));
        }
    }

    private static X509Certificate2? FindCertificate(SharePointListOptions options, string thumbprint)
    {
        using var store = new X509Store(options.CertificateStoreName, options.CertificateStoreLocation);
        store.Open(OpenFlags.ReadOnly);
        var certificates = store.Certificates.Find(X509FindType.FindByThumbprint, thumbprint, validOnly: false);
        return certificates.Count == 0 ? null : certificates[0];
    }

    private static X509Certificate2? LoadPemCertificate(SharePointListOptions options)
    {
        if (!string.IsNullOrWhiteSpace(options.CertificateBase64))
        {
            var pemText = System.Text.Encoding.UTF8.GetString(Convert.FromBase64String(options.CertificateBase64));
            return string.IsNullOrWhiteSpace(options.CertificatePassword)
                ? X509Certificate2.CreateFromPem(pemText)
                : X509Certificate2.CreateFromEncryptedPem(pemText, options.CertificatePassword, options.CertificatePassword);
        }

        if (!string.IsNullOrWhiteSpace(options.CertificatePath))
        {
            if (!File.Exists(options.CertificatePath))
            {
                return null;
            }

            var pemText = File.ReadAllText(options.CertificatePath);
            return string.IsNullOrWhiteSpace(options.CertificatePassword)
                ? X509Certificate2.CreateFromPem(pemText)
                : X509Certificate2.CreateFromEncryptedPem(pemText, options.CertificatePassword, options.CertificatePassword);
        }

        return null;
    }
}
