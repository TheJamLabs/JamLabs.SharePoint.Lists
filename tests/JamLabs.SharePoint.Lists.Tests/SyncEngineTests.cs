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

public sealed class SyncEngineTests
{
    [Fact]
    public async Task SyncEngine_uses_last_writer_wins_and_mirrors_missing_items()
    {
        var leftSeed = new[]
        {
            new CustomerRecord { ExternalId = "C-1", Name = "Contoso Old", Region = "EMEA", Modified = DateTimeOffset.Parse("2024-01-01T00:00:00Z") },
            new CustomerRecord { ExternalId = "C-3", Name = "Northwind", Region = "US", Modified = DateTimeOffset.Parse("2024-01-03T00:00:00Z") },
        };
        var rightSeed = new[]
        {
            new CustomerRecord { ExternalId = "C-1", Name = "Contoso New", Region = "EMEA", Modified = DateTimeOffset.Parse("2024-02-01T00:00:00Z") },
            new CustomerRecord { ExternalId = "C-2", Name = "Fabrikam", Region = "APAC", Modified = DateTimeOffset.Parse("2024-01-15T00:00:00Z") },
        };

        var left = new InMemorySyncEndpoint<CustomerRecord>(leftSeed, item => item.ExternalId);
        var right = new InMemorySyncEndpoint<CustomerRecord>(rightSeed, item => item.ExternalId);
        var engine = new SharePointSyncEngine();

        var report = await engine.SynchronizeAsync(
            left,
            right,
            new SyncOptions<CustomerRecord>(
                item => item.ExternalId,
                EqualityComparer: (a, b) => a.ExternalId == b.ExternalId && a.Name == b.Name && a.Region == b.Region && a.Modified == b.Modified,
                ModifiedSelector: item => item.Modified));

        Assert.Single(report.UpdatedLeft);
        Assert.Single(report.AddedToLeft);
        Assert.Single(report.AddedToRight);
        Assert.Single(report.Conflicts);
        Assert.Contains(left.Items, item => item.ExternalId == "C-1" && item.Name == "Contoso New");
        Assert.Contains(left.Items, item => item.ExternalId == "C-2");
        Assert.Contains(right.Items, item => item.ExternalId == "C-3");
    }
}
