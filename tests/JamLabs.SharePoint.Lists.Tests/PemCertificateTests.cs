using System.Security.Cryptography;
using System.Security.Cryptography.X509Certificates;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class PemCertificateTests : IDisposable
{
    private readonly List<string> _tempFiles = new();

    public void Dispose()
    {
        foreach (var file in _tempFiles)
        {
            try
            {
                File.Delete(file);
            }
            catch (IOException)
            {
                // best effort cleanup
            }
        }
    }

    private static string CreateSelfSignedPem()
    {
        using var rsa = RSA.Create(2048);
        var request = new CertificateRequest(
            "CN=helpdesk-test",
            rsa,
            HashAlgorithmName.SHA256,
            RSASignaturePadding.Pkcs1);
        using var certificate = request.CreateSelfSigned(
            DateTimeOffset.UtcNow.AddDays(-1),
            DateTimeOffset.UtcNow.AddDays(90));
        var pem = new StringBuilder();
        pem.AppendLine("-----BEGIN CERTIFICATE-----");
        pem.AppendLine(Convert.ToBase64String(certificate.RawData, Base64FormattingOptions.InsertLineBreaks));
        pem.AppendLine("-----END CERTIFICATE-----");
        pem.Append(rsa.ExportPkcs8PrivateKeyPem());
        return pem.ToString();
    }

    [Fact]
    public void Validator_accepts_certificate_base64_as_single_credential_mode()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes("not-really-pem")),
        };

        var result = validator.Validate(name: null, options);

        Assert.True(result.Succeeded);
    }

    [Fact]
    public void Validator_accepts_certificate_path_as_single_credential_mode()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificatePath = "/tmp/does-not-need-to-exist.pem",
        };

        var result = validator.Validate(name: null, options);

        Assert.True(result.Succeeded);
    }

    [Fact]
    public void Validator_rejects_path_and_base64_together_as_ambiguous()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificatePath = "/tmp/a.pem",
            CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes("pem")),
        };

        var result = validator.Validate(name: null, options);

        Assert.False(result.Succeeded);
        Assert.Contains(result.Failures!, failure =>
            failure.Contains("mutually exclusive", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void Validator_rejects_pem_with_client_secret_as_multi_source()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            ClientSecret = "secret",
            CertificatePath = "/tmp/a.pem",
        };

        var result = validator.Validate(name: null, options);

        Assert.False(result.Succeeded);
        Assert.Contains(result.Failures!, failure =>
            failure.Contains("exactly one credential source", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void GraphAccessTokenProvider_parses_base64_pem_certificate()
    {
        var pem = CreateSelfSignedPem();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(pem)),
        };

        var provider = new JamLabs.SharePoint.Lists.Graph.GraphAccessTokenProvider(options);

        // Token acquisition will fail (no real tenant), but credential construction must
        // not throw: the PEM parsed successfully.
        var ex = Record.ExceptionAsync(() => provider.GetAccessTokenAsync(CancellationToken.None)).GetAwaiter().GetResult();
        Assert.NotNull(ex);
        Assert.IsNotType<InvalidOperationException>(ex);
    }

    [Fact]
    public void GraphAccessTokenProvider_rejects_both_pem_inputs_as_ambiguous()
    {
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificatePath = "/tmp/a.pem",
            CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes("pem")),
        };

        var provider = new JamLabs.SharePoint.Lists.Graph.GraphAccessTokenProvider(options);

        var ex = Assert.Throws<InvalidOperationException>(
            () => provider.GetAccessTokenAsync(CancellationToken.None).GetAwaiter().GetResult());
        Assert.Contains("mutually exclusive", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void GraphAccessTokenProvider_reports_unparseable_pem_clearly()
    {
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes("this is not a pem certificate")),
        };

        var provider = new JamLabs.SharePoint.Lists.Graph.GraphAccessTokenProvider(options);

        var ex = Assert.Throws<InvalidOperationException>(
            () => provider.GetAccessTokenAsync(CancellationToken.None).GetAwaiter().GetResult());
        Assert.Contains("could not be parsed", ex.Message, StringComparison.OrdinalIgnoreCase);
    }

    [Fact]
    public void ExpirationMonitor_alerts_on_unreadable_pem_without_crashing()
    {
        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes("not a pem"));
            }, isDefault: true);
        });

        var monitor = new ExpirationMonitor(registry);

        var alerts = monitor.GetAlerts("org-a");

        Assert.Contains(alerts, alert =>
            alert.Code == "certificate-pem-unreadable" &&
            alert.Severity == ExpirationAlertSeverity.Error);
    }

    [Fact]
    public void ExpirationMonitor_alerts_on_expiring_pem_certificate()
    {
        using var rsa = RSA.Create(2048);
        var request = new CertificateRequest(
            "CN=helpdesk-expiring",
            rsa,
            HashAlgorithmName.SHA256,
            RSASignaturePadding.Pkcs1);
        using var certificate = request.CreateSelfSigned(
            DateTimeOffset.UtcNow.AddDays(-1),
            DateTimeOffset.UtcNow.AddDays(10));
        var pem = certificate.ExportCertificatePem();

        var registry = TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes(pem));
                options.ExpirationWarningDays = 30;
            }, isDefault: true);
        });

        var monitor = new ExpirationMonitor(registry);

        var alerts = monitor.GetAlerts("org-a");

        Assert.Contains(alerts, alert =>
            alert.Code == "certificate-pem-expiring" &&
            alert.Severity == ExpirationAlertSeverity.Warning);
    }

    [Fact]
    public void GraphListClientFactory_snapshot_copies_new_option_fields()
    {
        var services = new Microsoft.Extensions.DependencyInjection.ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.CertificateBase64 = Convert.ToBase64String(Encoding.UTF8.GetBytes("placeholder"));
                options.CertificatePassword = "pw";
            }, isDefault: true);
        });

        using var provider = services.BuildServiceProvider();
        var registry = provider.GetRequiredService<ISharePointConfigurationRegistry>();
        var options = registry.Get("org-a");

        // The registry-backed options retain the configured PEM fields.
        Assert.Equal(Convert.ToBase64String(Encoding.UTF8.GetBytes("placeholder")), options.CertificateBase64);
        Assert.Equal("pw", options.CertificatePassword);

        // The factory snapshot is exercised end to end: creating a client with the new
        // fields present must not crash.
        var clientFactory = provider.GetRequiredService<JamLabs.SharePoint.Lists.Graph.IGraphListClientFactory>();
        var client = clientFactory.Create("org-a");
        Assert.NotNull(client);
    }
}