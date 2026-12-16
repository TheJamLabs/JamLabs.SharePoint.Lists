using System.Diagnostics;
using JamLabs.SharePoint.Lists.Coordination;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Provisioning;
using JamLabs.SharePoint.Lists.Status;

namespace JamLabs.SharePoint.Lists.Provisioning;

public sealed class ProvisioningOrchestrator : IProvisioningOrchestrator
{
    private readonly ISchemaDiffEngine _schemaDiffEngine;
    private readonly ISchemaInventoryProvider _schemaInventoryProvider;
    private readonly IProvisioningOperationExecutor _operationExecutor;
    private readonly IDiagnosticsEmitter _diagnosticsEmitter;
    private readonly IMetricsEmitter _metricsEmitter;
    private readonly IDistributedLockProvider _lockProvider;
    private readonly IOperationalStatusStore _statusStore;

    public ProvisioningOrchestrator(
        ISchemaInventoryProvider schemaInventoryProvider,
        ISchemaDiffEngine schemaDiffEngine,
        IProvisioningOperationExecutor operationExecutor,
        IDiagnosticsEmitter diagnosticsEmitter,
        IMetricsEmitter metricsEmitter,
        IDistributedLockProvider? lockProvider = null,
        IOperationalStatusStore? statusStore = null)
    {
        _schemaInventoryProvider = schemaInventoryProvider;
        _schemaDiffEngine = schemaDiffEngine;
        _operationExecutor = operationExecutor;
        _diagnosticsEmitter = diagnosticsEmitter;
        _metricsEmitter = metricsEmitter;
        _lockProvider = lockProvider ?? new NoOpDistributedLockProvider();
        _statusStore = statusStore ?? new InMemoryOperationalStatusStore();
    }

    public async Task<SchemaReconciliationPlan> BuildPlanAsync(
        string organizationKey,
        ListSchemaDefinition declaredSchema,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        ArgumentNullException.ThrowIfNull(declaredSchema);

        var existingSchema = await _schemaInventoryProvider
            .GetCurrentSchemaAsync(
                organizationKey,
                declaredSchema.ListName,
                cancellationToken,
                listId,
                enableNameFallback)
            .ConfigureAwait(false);

        return _schemaDiffEngine.BuildPlan(declaredSchema, existingSchema);
    }

    public async Task<ProvisioningResult> ReconcileAsync(
        string organizationKey,
        ListSchemaDefinition declaredSchema,
        ProvisioningExecutionMode mode,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        ArgumentNullException.ThrowIfNull(declaredSchema);

        var plan = await BuildPlanAsync(
                organizationKey,
                declaredSchema,
                cancellationToken,
                listId,
                enableNameFallback)
            .ConfigureAwait(false);
        await _metricsEmitter.EmitProvisioningDriftAsync(
            new ProvisioningDriftMetric(
                organizationKey,
                declaredSchema.ListName,
                declaredSchema.ModelName,
                ConflictCount: plan.Operations.Count(operation => operation.OperationType == SchemaReconciliationOperationType.Conflict),
                BreakingOperationCount: plan.Operations.Count(operation => operation.IsBreaking),
                PendingOperationCount: plan.Operations.Count(operation => operation.OperationType != SchemaReconciliationOperationType.NoOp)),
            cancellationToken).ConfigureAwait(false);

        var warnings = new List<string>();
        var errors = new List<string>();
        var results = new List<ProvisioningOperationResult>();
        var listScope = listId ?? declaredSchema.ListName;

        await using var lockHandle = await _lockProvider
            .AcquireAsync(
                new DistributedLockRequest(
                    organizationKey,
                    listScope,
                    "provisioning.reconcile",
                    TimeSpan.FromSeconds(30),
                    TimeSpan.FromMilliseconds(250)),
                cancellationToken)
            .ConfigureAwait(false);
        if (lockHandle.Outcome != DistributedLockOutcome.Acquired)
        {
            var message = lockHandle.Message ?? "Provisioning reconcile skipped because the distributed lock could not be acquired.";
            warnings.Add(message);
            await _diagnosticsEmitter.EmitAsync(
                new DiagnosticsEvent(
                    "provisioning.reconcile.lock",
                    organizationKey,
                    SiteId: null,
                    listScope,
                    declaredSchema.ModelName,
                    TimeSpan.Zero,
                    DiagnosticsSeverity.Warning,
                    message,
                    FrameworkErrorCategory.GraphTransientFailure),
                cancellationToken).ConfigureAwait(false);

            return new ProvisioningResult(mode, results, warnings, errors);
        }

        foreach (var operation in plan.Operations)
        {
            cancellationToken.ThrowIfCancellationRequested();
            var operationStart = Stopwatch.GetTimestamp();

            if (operation.OperationType == SchemaReconciliationOperationType.NoOp)
            {
                results.Add(new ProvisioningOperationResult(
                    operation.ListName,
                    operation.ColumnName,
                    operation.OperationType,
                    ProvisioningOperationStatus.NoOp,
                    operation.IsBreaking,
                    "Already compliant.",
                    null));
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    ProvisioningOperationStatus.NoOp,
                    "Schema already compliant.",
                    null,
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
                continue;
            }

            if (operation.OperationType == SchemaReconciliationOperationType.Conflict)
            {
                warnings.Add(
                    $"Conflict for '{operation.ListName}/{operation.ColumnName}': potential breaking change detected.");
                results.Add(new ProvisioningOperationResult(
                    operation.ListName,
                    operation.ColumnName,
                    operation.OperationType,
                    ProvisioningOperationStatus.Conflict,
                    operation.IsBreaking,
                    "Breaking change requires explicit handling.",
                    null));
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    ProvisioningOperationStatus.Conflict,
                    "Breaking change conflict detected during reconciliation.",
                    FrameworkErrorCategory.SchemaConflict,
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
                continue;
            }

            if (mode == ProvisioningExecutionMode.ValidateOnly)
            {
                results.Add(new ProvisioningOperationResult(
                    operation.ListName,
                    operation.ColumnName,
                    operation.OperationType,
                    ProvisioningOperationStatus.Skipped,
                    operation.IsBreaking,
                    "ValidateOnly mode: operation not applied.",
                    null));
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    ProvisioningOperationStatus.Skipped,
                    "ValidateOnly mode skipped operation.",
                    null,
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
                continue;
            }

            if (mode == ProvisioningExecutionMode.ApplyNonBreaking && !operation.IsAllowedInApplyNonBreaking)
            {
                warnings.Add(
                    $"Skipped breaking operation '{operation.OperationType}' for '{operation.ListName}/{operation.ColumnName}' in ApplyNonBreaking mode.");
                results.Add(new ProvisioningOperationResult(
                    operation.ListName,
                    operation.ColumnName,
                    operation.OperationType,
                    ProvisioningOperationStatus.Skipped,
                    operation.IsBreaking,
                    "Skipped by ApplyNonBreaking policy.",
                    null));
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    ProvisioningOperationStatus.Skipped,
                    "Operation skipped by ApplyNonBreaking policy.",
                    null,
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
                continue;
            }

            if (mode == ProvisioningExecutionMode.ReconcileNoDelete &&
                operation.OperationType == SchemaReconciliationOperationType.DeleteColumn)
            {
                // No-delete reconciliation (ADR-0009): the plan still reports the drift,
                // but column deletion is never executed.
                warnings.Add(
                    $"Skipped DeleteColumn for '{operation.ListName}/{operation.ColumnName}': no-delete reconciliation mode suppresses column deletion.");
                results.Add(new ProvisioningOperationResult(
                    operation.ListName,
                    operation.ColumnName,
                    operation.OperationType,
                    ProvisioningOperationStatus.Skipped,
                    operation.IsBreaking,
                    "Skipped by ReconcileNoDelete policy.",
                    null));
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    ProvisioningOperationStatus.Skipped,
                    "Operation skipped by ReconcileNoDelete policy.",
                    null,
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
                continue;
            }

            ProvisioningExecutionOutcome execution;
            try
            {
                execution = await _operationExecutor
                    .ExecuteAsync(
                        organizationKey,
                        operation,
                        cancellationToken,
                        listId,
                        enableNameFallback)
                    .ConfigureAwait(false);
            }
            catch (HttpRequestException ex)
            {
                execution = new ProvisioningExecutionOutcome(
                    ProvisioningOperationStatus.Failed,
                    CorrelationId: null,
                    Message: ex.Message);
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    ProvisioningOperationStatus.Failed,
                    ex.Message,
                    FrameworkErrorClassifier.Classify(ex),
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
            }
            catch (InvalidOperationException ex)
            {
                execution = new ProvisioningExecutionOutcome(
                    ProvisioningOperationStatus.Failed,
                    CorrelationId: null,
                    Message: ex.Message);
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    ProvisioningOperationStatus.Failed,
                    ex.Message,
                    FrameworkErrorClassifier.Classify(ex),
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
            }

            if (execution.Status == ProvisioningOperationStatus.Failed && !string.IsNullOrWhiteSpace(execution.Message))
            {
                errors.Add(execution.Message);
            }

            results.Add(new ProvisioningOperationResult(
                operation.ListName,
                operation.ColumnName,
                operation.OperationType,
                execution.Status,
                operation.IsBreaking,
                execution.Message,
                execution.CorrelationId));

            if (execution.Status != ProvisioningOperationStatus.Failed)
            {
                await EmitOperationDiagnosticsAsync(
                    operation,
                    organizationKey,
                    declaredSchema.ModelName,
                    execution.Status,
                    execution.Message ?? "Provisioning operation executed.",
                    null,
                    Stopwatch.GetElapsedTime(operationStart),
                    cancellationToken).ConfigureAwait(false);
            }
        }

        await _statusStore.RecordProvisioningAsync(
            organizationKey,
            listScope,
            driftCount: plan.Operations.Count(operation => operation.OperationType != SchemaReconciliationOperationType.NoOp),
            DateTimeOffset.UtcNow,
            cancellationToken).ConfigureAwait(false);

        return new ProvisioningResult(mode, results, warnings, errors);
    }

    private ValueTask EmitOperationDiagnosticsAsync(
        SchemaReconciliationOperation operation,
        string organizationKey,
        string modelName,
        ProvisioningOperationStatus status,
        string message,
        FrameworkErrorCategory? errorCategory,
        TimeSpan duration,
        CancellationToken cancellationToken)
    {
        var severity = status switch
        {
            ProvisioningOperationStatus.Failed => DiagnosticsSeverity.Error,
            ProvisioningOperationStatus.Conflict => DiagnosticsSeverity.Warning,
            _ => DiagnosticsSeverity.Info,
        };

        return _diagnosticsEmitter.EmitAsync(
            new DiagnosticsEvent(
                "provisioning.reconcile.operation",
                organizationKey,
                SiteId: null,
                operation.ListName,
                modelName,
                duration,
                severity,
                message,
                errorCategory),
            cancellationToken);
    }
}
