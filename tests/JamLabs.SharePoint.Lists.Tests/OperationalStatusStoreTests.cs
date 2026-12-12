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

public sealed class OperationalStatusStoreTests
{
    [Fact]
    public async Task InMemoryOperationalStatusStore_returns_unified_status_summary()
    {
        var store = new InMemoryOperationalStatusStore();
        await store.RecordProvisioningAsync("org-a", "list-1", driftCount: 2, DateTimeOffset.UtcNow, CancellationToken.None);
        await store.RecordPermissionAsync("org-a", "list-1", PermissionStateOutcome.Partial, DateTimeOffset.UtcNow, CancellationToken.None);
        await store.RecordMigrationAsync("org-a", "list-1", "v2", succeeded: true, DateTimeOffset.UtcNow, CancellationToken.None);

        var statuses = await store.GetStatusAsync("org-a", CancellationToken.None);
        var status = Assert.Single(statuses);

        Assert.Equal("org-a", status.OrganizationKey);
        Assert.Equal("list-1", status.ListScope);
        Assert.Equal(2, status.DriftCount);
        Assert.Equal(PermissionStateOutcome.Partial, status.PermissionOutcome);
        Assert.Equal("v2", status.MigrationVersion);
        Assert.True(status.LastMigrationSucceeded);
        Assert.NotNull(status.LastReconcileAt);
        Assert.NotNull(status.LastMigrationAt);
    }
}
