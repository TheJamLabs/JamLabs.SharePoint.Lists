using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class ProvisioningNoDeleteTests
{
    private static ProvisioningOrchestrator CreateOrchestrator(
        ExistingListSchema existing,
        out RecordingProvisioningOperationExecutor executor,
        out RecordingDiagnosticsEmitter diagnostics)
    {
        executor = new RecordingProvisioningOperationExecutor();
        diagnostics = new RecordingDiagnosticsEmitter();
        return new ProvisioningOrchestrator(
            new StaticSchemaInventoryProvider(existing),
            new SchemaDiffEngine(),
            executor,
            diagnostics,
            new RecordingMetricsEmitter());
    }

    private static ListSchemaDefinition DeclaredWithExtraColumn() => new(
        "RiskRegister",
        "RiskRecord",
        "v1",
        new[]
        {
            new ColumnSchemaDefinition("Title", SharePointColumnType.Text),
        });

    private static ExistingListSchema ExistingWithExtraColumn() => new(
        "RiskRegister",
        new[]
        {
            new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
            new ExistingColumnSchema("LegacyColumn", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
        });

    [Fact]
    public async Task ReconcileNoDelete_skips_delete_column_and_never_executes_it()
    {
        var orchestrator = CreateOrchestrator(
            ExistingWithExtraColumn(),
            out var executor,
            out var diagnostics);

        var result = await orchestrator.ReconcileAsync(
            "org-a",
            DeclaredWithExtraColumn(),
            ProvisioningExecutionMode.ReconcileNoDelete,
            CancellationToken.None);

        var delete = Assert.Single(result.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.DeleteColumn);
        Assert.Equal(ProvisioningOperationStatus.Skipped, delete.Status);
        Assert.Contains("ReconcileNoDelete", delete.Message, StringComparison.Ordinal);

        Assert.DoesNotContain(executor.ExecutedOperations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.DeleteColumn);

        Assert.Contains(result.Warnings, warning =>
            warning.Contains("no-delete reconciliation", StringComparison.OrdinalIgnoreCase));
        Assert.Contains(diagnostics.Events, diagnosticsEvent =>
            diagnosticsEvent.OperationName == "provisioning.reconcile.operation" &&
            diagnosticsEvent.Message.Contains("ReconcileNoDelete", StringComparison.Ordinal));
    }

    [Fact]
    public async Task ReconcileNoDelete_still_reports_the_drift_in_the_plan()
    {
        var orchestrator = CreateOrchestrator(
            ExistingWithExtraColumn(),
            out var executor,
            out _);

        var result = await orchestrator.ReconcileAsync(
            "org-a",
            DeclaredWithExtraColumn(),
            ProvisioningExecutionMode.ReconcileNoDelete,
            CancellationToken.None);

        // The plan still shows the DeleteColumn operation (drift visible), it is just not executed.
        Assert.Contains(result.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.DeleteColumn &&
            operation.ColumnName == "LegacyColumn");
        Assert.Empty(executor.ExecutedOperations);
    }

    [Fact]
    public async Task ReconcileNoDelete_applies_non_delete_operations_like_apply_all_allowed()
    {
        var declared = new ListSchemaDefinition(
            "RiskRegister",
            "RiskRecord",
            "v2",
            new[]
            {
                new ColumnSchemaDefinition("Title", SharePointColumnType.Text),
                new ColumnSchemaDefinition("Region", SharePointColumnType.Text),
            });
        var existing = new ExistingListSchema(
            "RiskRegister",
            new[]
            {
                new ExistingColumnSchema("Title", SharePointColumnType.Text, Required: false, DefaultValue: null, IsIndexed: false),
            });

        var orchestrator = CreateOrchestrator(existing, out var executor, out _);

        var result = await orchestrator.ReconcileAsync(
            "org-a",
            declared,
            ProvisioningExecutionMode.ReconcileNoDelete,
            CancellationToken.None);

        var create = Assert.Single(result.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.CreateColumn);
        Assert.Equal(ProvisioningOperationStatus.Applied, create.Status);
        Assert.Single(executor.ExecutedOperations);
        Assert.Equal("Region", executor.ExecutedOperations[0].ColumnName);
    }

    [Fact]
    public async Task ApplyAllAllowed_still_executes_delete_column_unchanged()
    {
        var orchestrator = CreateOrchestrator(
            ExistingWithExtraColumn(),
            out var executor,
            out _);

        var result = await orchestrator.ReconcileAsync(
            "org-a",
            DeclaredWithExtraColumn(),
            ProvisioningExecutionMode.ApplyAllAllowed,
            CancellationToken.None);

        Assert.Contains(result.Operations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.DeleteColumn &&
            operation.Status == ProvisioningOperationStatus.Applied);
        Assert.Contains(executor.ExecutedOperations, operation =>
            operation.OperationType == SchemaReconciliationOperationType.DeleteColumn);
    }
}