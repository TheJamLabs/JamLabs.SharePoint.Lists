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

public sealed class MigrationPlanRegistryTests
{
    [Fact]
    public void MigrationPlanRegistry_rejects_duplicate_edges()
    {
        var registry = new InMemoryMigrationPlanRegistry();
        registry.Register(new MigrationPlanDefinition(
            "RiskRegister",
            "RiskRecord",
            "v1",
            "v2",
            new[] { new SchemaMigrationStep("s1", 1, "step", false, ct => Task.CompletedTask) }));

        var exception = Assert.Throws<InvalidOperationException>(() =>
            registry.Register(new MigrationPlanDefinition(
                "RiskRegister",
                "RiskRecord",
                "v1",
                "v2",
                new[] { new SchemaMigrationStep("s2", 1, "step", false, ct => Task.CompletedTask) })));

        Assert.Contains("Duplicate migration edge", exception.Message, StringComparison.OrdinalIgnoreCase);
    }
}
