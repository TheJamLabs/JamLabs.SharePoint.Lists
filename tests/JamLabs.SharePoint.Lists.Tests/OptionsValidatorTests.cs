using System.Net;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Coordination;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;
using JamLabs.SharePoint.Lists.Migrations;
using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Permissions;
using JamLabs.SharePoint.Lists.Provisioning;
using JamLabs.SharePoint.Lists.Recommendations;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Status;
using JamLabs.SharePoint.Lists.Sync;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class OptionsValidatorTests
{
    [Fact]
    public void OptionsValidator_rejects_multiple_credential_sources()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            ClientSecret = "secret",
            CertificateThumbprint = "thumbprint",
        };

        var result = validator.Validate(name: null, options);

        Assert.False(result.Succeeded);
        Assert.NotNull(result.Failures);
        Assert.Contains(result.Failures, failure => failure.Contains("exactly one credential source", StringComparison.OrdinalIgnoreCase));
    }

    [Fact]
    public void OptionsValidator_accepts_managed_identity_credential_mode()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            UseManagedIdentity = true,
            ManagedIdentityClientId = "mi-client",
        };

        var result = validator.Validate(name: null, options);

        Assert.True(result.Succeeded);
    }

    [Fact]
    public void OptionsValidator_accepts_certificate_credential_mode()
    {
        var validator = new SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TenantId = "tenant",
            ClientId = "client",
            SiteId = "site",
            ListId = "list",
            CertificateThumbprint = "thumbprint",
        };

        var result = validator.Validate(name: null, options);

        Assert.True(result.Succeeded);
    }
}
