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

public sealed class ExpirationMonitorTests
{
    [Fact]
    public void ExpirationMonitor_aggregates_alerts_per_org()
    {
        var monitor = new ExpirationMonitor(TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
                options.ClientSecretExpiresOn = new DateTimeOffset(2026, 7, 1, 0, 0, 0, TimeSpan.Zero);
                options.ExpirationWarningDays = 10;
            });
            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
                options.ClientSecretExpiresOn = new DateTimeOffset(2026, 9, 1, 0, 0, 0, TimeSpan.Zero);
                options.ExpirationWarningDays = 10;
            }, isDefault: true);
        }));

        var alerts = monitor.GetAllAlerts(new DateTimeOffset(2026, 6, 27, 0, 0, 0, TimeSpan.Zero));

        Assert.Single(alerts["org-a"]);
        Assert.Empty(alerts["org-b"]);
    }

    [Fact]
    public void ExpirationMonitor_emits_managed_identity_health_signal()
    {
        var monitor = new ExpirationMonitor(TestHelpers.CreateRegistry(builder =>
        {
            builder.AddOrganization("org-mi", options =>
            {
                options.TenantId = "tenant";
                options.ClientId = "client";
                options.SiteId = "site";
                options.ListId = "list";
                options.UseManagedIdentity = true;
            }, isDefault: true);
        }));

        var alerts = monitor.GetAlerts("org-mi");

        Assert.Contains(alerts, alert => alert.Code == "managed-identity-enabled");
    }
}
