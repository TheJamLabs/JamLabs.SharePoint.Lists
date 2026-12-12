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

public sealed class MigrationTargetExecutorTests
{
    [Fact]
    public async Task MigrationTargetExecutor_uses_latest_successful_version_as_start()
    {
        var historyStore = new InMemoryMigrationHistoryStore();
        await historyStore.AppendAsync(
            TestHelpers.CreateMigrationEntry("org-a", "RiskRegister", "v0", "v1"),
            CancellationToken.None);
        var registry = new InMemoryMigrationPlanRegistry();
        registry.Register(new MigrationPlanDefinition(
            "RiskRegister",
            "RiskRecord",
            "v1",
            "v2",
            new[] { new SchemaMigrationStep("s1", 1, "step-1", false, ct => Task.CompletedTask) }));
        var resolver = new MigrationPlanResolver(registry);
        var executor = new MigrationExecutor(new AllowAllMigrationApprovalPolicy(), historyStore, new RecordingMetricsEmitter());
        var targetExecutor = new MigrationTargetExecutor(historyStore, resolver, executor);

        var result = await targetExecutor.ExecuteToTargetAsync(
            "org-a",
            "RiskRegister",
            "RiskRecord",
            "v2",
            CancellationToken.None);

        Assert.True(result.Succeeded);
        Assert.Single(result.Steps);
        Assert.Equal("v1", result.FromVersion);
        Assert.Equal("v2", result.ToVersion);
    }
}
