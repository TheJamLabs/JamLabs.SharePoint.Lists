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

public sealed class MigrationExecutorTests
{
    [Fact]
    public async Task MigrationExecutor_runs_ordered_steps_and_records_history()
    {
        var executionOrder = new List<string>();
        var historyStore = new InMemoryMigrationHistoryStore();
        var metrics = new RecordingMetricsEmitter();
        var executor = new MigrationExecutor(new AllowAllMigrationApprovalPolicy(), historyStore, metrics);
        var context = new SchemaMigrationContext("org-a", "RiskRegister", "RiskRecord", "v1", "v2");
        var steps = new[]
        {
            new SchemaMigrationStep("step-2", 2, "Second", IsDestructive: false, async ct =>
            {
                ct.ThrowIfCancellationRequested();
                executionOrder.Add("step-2");
                await Task.CompletedTask;
            }),
            new SchemaMigrationStep("step-1", 1, "First", IsDestructive: false, async ct =>
            {
                ct.ThrowIfCancellationRequested();
                executionOrder.Add("step-1");
                await Task.CompletedTask;
            }),
        };

        var result = await executor.ExecuteAsync(context, steps, CancellationToken.None);
        var history = await historyStore.GetHistoryAsync("org-a", "RiskRegister", CancellationToken.None);

        Assert.True(result.Succeeded);
        Assert.Equal(new[] { "step-1", "step-2" }, executionOrder);
        Assert.Equal(2, result.Steps.Count);
        Assert.Single(history);
        Assert.Equal("v2", history[0].ToVersion);
        Assert.Single(metrics.MigrationOutcomes);
        Assert.True(metrics.MigrationOutcomes[0].Succeeded);
    }

    [Fact]
    public async Task MigrationExecutor_blocks_destructive_steps_without_approval()
    {
        var historyStore = new InMemoryMigrationHistoryStore();
        var executor = new MigrationExecutor(new DenyDestructiveMigrationApprovalPolicy(), historyStore, new RecordingMetricsEmitter());
        var context = new SchemaMigrationContext("org-a", "RiskRegister", "RiskRecord", "v1", "v3");
        var steps = new[]
        {
            new SchemaMigrationStep("step-safe", 1, "Safe", IsDestructive: false, ct => Task.CompletedTask),
            new SchemaMigrationStep("step-destructive", 2, "Drop column", IsDestructive: true, ct => Task.CompletedTask),
        };

        var result = await executor.ExecuteAsync(context, steps, CancellationToken.None);

        Assert.False(result.Succeeded);
        Assert.Contains(result.Errors, error => error.Contains("not approved", StringComparison.OrdinalIgnoreCase));
        Assert.Contains("step-safe", result.RollbackGuidance, StringComparison.OrdinalIgnoreCase);
    }
}
