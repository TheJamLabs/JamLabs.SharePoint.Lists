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

public sealed class ProvisioningOrchestratorTests
{
    [Fact]
    public async Task ProvisioningOrchestrator_honors_validate_and_nonbreaking_execution_modes()
    {
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v3",
            new[]
            {
                new ColumnSchemaDefinition("Title", SharePointColumnType.Text),
                new ColumnSchemaDefinition("Category", SharePointColumnType.Choice, Required: true),
                new ColumnSchemaDefinition("Region", SharePointColumnType.Text),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
                new ExistingColumnSchema("Category", SharePointColumnType.Choice, Required: false, DefaultValue: null, IsIndexed: false),
            });

        var inventoryProvider = new StaticSchemaInventoryProvider(existing);
        var executor = new RecordingProvisioningOperationExecutor();
        var metrics = new RecordingMetricsEmitter();
        var orchestrator = new ProvisioningOrchestrator(
            inventoryProvider,
            new SchemaDiffEngine(),
            executor,
            new RecordingDiagnosticsEmitter(),
            metrics);

        var validateOnlyResult = await orchestrator.ReconcileAsync(
            "org-a",
            declared,
            ProvisioningExecutionMode.ValidateOnly,
            CancellationToken.None);

        Assert.Empty(executor.ExecutedOperations);
        Assert.Contains(validateOnlyResult.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.CreateColumn &&
            operation.Status == ProvisioningOperationStatus.Skipped);
        Assert.Contains(validateOnlyResult.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.Conflict &&
            operation.Status == ProvisioningOperationStatus.Conflict);

        var applyNonBreakingResult = await orchestrator.ReconcileAsync(
            "org-a",
            declared,
            ProvisioningExecutionMode.ApplyNonBreaking,
            CancellationToken.None);

        Assert.Single(executor.ExecutedOperations);
        Assert.Equal("Region", executor.ExecutedOperations[0].ColumnName);
        Assert.Contains(applyNonBreakingResult.Operations, operation =>
            operation.ColumnName == "Region" &&
            operation.Status == ProvisioningOperationStatus.Applied &&
            operation.CorrelationId is not null);
        Assert.Contains(applyNonBreakingResult.Operations, operation =>
            operation.ColumnName == "Category" &&
            operation.Status == ProvisioningOperationStatus.Conflict);
        Assert.Equal(2, metrics.ProvisioningDrifts.Count);
        Assert.All(metrics.ProvisioningDrifts, metric => Assert.True(metric.PendingOperationCount > 0));
    }

    [Fact]
    public async Task ProvisioningOrchestrator_returns_warning_when_lock_is_not_acquired()
    {
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v1",
            new[]
            {
                new ColumnSchemaDefinition("Title", SharePointColumnType.Text),
            });
        var existing = new ExistingListSchema("RiskRegister", Array.Empty<ExistingColumnSchema>());

        var orchestrator = new ProvisioningOrchestrator(
            new StaticSchemaInventoryProvider(existing),
            new SchemaDiffEngine(),
            new RecordingProvisioningOperationExecutor(),
            new RecordingDiagnosticsEmitter(),
            new RecordingMetricsEmitter(),
            new StubDistributedLockProvider(DistributedLockOutcome.TimedOut, "lock timeout"));

        var result = await orchestrator.ReconcileAsync(
            "org-a",
            declared,
            ProvisioningExecutionMode.ApplyAllAllowed,
            CancellationToken.None);

        Assert.Empty(result.Operations);
        Assert.Contains(result.Warnings, warning => warning.Contains("lock timeout", StringComparison.OrdinalIgnoreCase));
    }
}
