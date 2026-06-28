using JamLabs.SharePoint.Lists.Migrations;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Coordination;
using JamLabs.SharePoint.Lists.Status;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class MigrationExecutor : IMigrationExecutor
{
    private readonly IMigrationApprovalPolicy _approvalPolicy;
    private readonly IMigrationHistoryStore _historyStore;
    private readonly IMetricsEmitter _metricsEmitter;
    private readonly IDistributedLockProvider _lockProvider;
    private readonly IOperationalStatusStore _statusStore;

    public MigrationExecutor(
        IMigrationApprovalPolicy approvalPolicy,
        IMigrationHistoryStore historyStore,
        IMetricsEmitter metricsEmitter,
        IDistributedLockProvider? lockProvider = null,
        IOperationalStatusStore? statusStore = null)
    {
        _approvalPolicy = approvalPolicy;
        _historyStore = historyStore;
        _metricsEmitter = metricsEmitter;
        _lockProvider = lockProvider ?? new NoOpDistributedLockProvider();
        _statusStore = statusStore ?? new InMemoryOperationalStatusStore();
    }

    public async Task<MigrationExecutionResult> ExecuteAsync(
        SchemaMigrationContext context,
        IReadOnlyList<SchemaMigrationStep> steps,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(context);
        ArgumentNullException.ThrowIfNull(steps);

        if (string.IsNullOrWhiteSpace(context.OrganizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(context));
        }

        if (string.IsNullOrWhiteSpace(context.ListName))
        {
            throw new ArgumentException("List name is required.", nameof(context));
        }

        if (string.IsNullOrWhiteSpace(context.TargetVersion))
        {
            throw new ArgumentException("Target version is required.", nameof(context));
        }

        ValidateStepShape(steps);

        await using var lockHandle = await _lockProvider
            .AcquireAsync(
                new DistributedLockRequest(
                    context.OrganizationKey,
                    context.ListName,
                    "migration.execute",
                    TimeSpan.FromSeconds(30),
                    TimeSpan.FromMilliseconds(250)),
                cancellationToken)
            .ConfigureAwait(false);
        if (lockHandle.Outcome != DistributedLockOutcome.Acquired)
        {
            return new MigrationExecutionResult(
                context.OrganizationKey,
                context.ListName,
                context.CurrentVersion ?? "unversioned",
                context.TargetVersion,
                Succeeded: false,
                Steps: Array.Empty<MigrationStepResult>(),
                RollbackGuidance: "No rollback actions were executed.",
                Warnings: new[] { lockHandle.Message ?? "Migration skipped because lock acquisition failed." },
                Errors: new[] { "Distributed lock acquisition failed." });
        }

        var orderedSteps = steps.OrderBy(step => step.Order).ToArray();
        var warnings = new List<string>();
        var errors = new List<string>();
        var stepResults = new List<MigrationStepResult>();
        var rollbackSteps = new List<string>();

        foreach (var step in orderedSteps)
        {
            cancellationToken.ThrowIfCancellationRequested();

            if (step.IsDestructive)
            {
                var approved = await _approvalPolicy
                    .ApproveAsync(context, step, cancellationToken)
                    .ConfigureAwait(false);
                if (!approved)
                {
                    var message = $"Destructive step '{step.StepId}' was not approved.";
                    errors.Add(message);
                    stepResults.Add(new MigrationStepResult(step.StepId, step.Order, false, true, message));
                    break;
                }
            }

            try
            {
                await step.ExecuteAsync(cancellationToken).ConfigureAwait(false);
                stepResults.Add(new MigrationStepResult(step.StepId, step.Order, true, step.IsDestructive, null));
                rollbackSteps.Insert(0, $"Revert step '{step.StepId}' changes.");
            }
            catch (InvalidOperationException ex)
            {
                errors.Add(ex.Message);
                stepResults.Add(new MigrationStepResult(step.StepId, step.Order, false, step.IsDestructive, ex.Message));
                break;
            }
            catch (HttpRequestException ex)
            {
                errors.Add(ex.Message);
                stepResults.Add(new MigrationStepResult(step.StepId, step.Order, false, step.IsDestructive, ex.Message));
                break;
            }
        }

        if (stepResults.Count == 0)
        {
            warnings.Add("No migration steps were executed.");
        }

        var succeeded = errors.Count == 0;
        var fromVersion = context.CurrentVersion ?? "unversioned";
        var rollbackGuidance = succeeded
            ? "No rollback required."
            : rollbackSteps.Count == 0
                ? "No rollback actions were executed prior to failure."
                : string.Join(Environment.NewLine, rollbackSteps);

        var result = new MigrationExecutionResult(
            context.OrganizationKey,
            context.ListName,
            fromVersion,
            context.TargetVersion,
            succeeded,
            stepResults,
            rollbackGuidance,
            warnings,
            errors);

        await _historyStore.AppendAsync(
            new MigrationHistoryEntry(
                context.OrganizationKey,
                context.ListName,
                context.ModelName,
                context.CurrentVersion,
                context.TargetVersion,
                DateTimeOffset.UtcNow,
                result.Succeeded,
                result.Steps,
                result.Warnings,
                result.Errors,
                result.RollbackGuidance),
            cancellationToken).ConfigureAwait(false);

        await _metricsEmitter.EmitMigrationOutcomeAsync(
            new MigrationOutcomeMetric(
                context.OrganizationKey,
                context.ListName,
                fromVersion,
                context.TargetVersion,
                result.Succeeded,
                ExecutedSteps: result.Steps.Count(step => step.Succeeded),
                FailedSteps: result.Steps.Count(step => !step.Succeeded)),
            cancellationToken).ConfigureAwait(false);

        await _statusStore.RecordMigrationAsync(
            context.OrganizationKey,
            context.ListName,
            context.TargetVersion,
            result.Succeeded,
            DateTimeOffset.UtcNow,
            cancellationToken).ConfigureAwait(false);

        return result;
    }

    private static void ValidateStepShape(IReadOnlyList<SchemaMigrationStep> steps)
    {
        var duplicateOrder = steps
            .GroupBy(step => step.Order)
            .FirstOrDefault(group => group.Count() > 1);
        if (duplicateOrder is not null)
        {
            throw new InvalidOperationException($"Duplicate migration order '{duplicateOrder.Key}' detected.");
        }

        var duplicateId = steps
            .GroupBy(step => step.StepId, StringComparer.OrdinalIgnoreCase)
            .FirstOrDefault(group => group.Count() > 1);
        if (duplicateId is not null)
        {
            throw new InvalidOperationException($"Duplicate migration step id '{duplicateId.Key}' detected.");
        }
    }
}
