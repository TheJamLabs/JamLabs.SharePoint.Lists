namespace JamLabs.SharePoint.Lists.Diagnostics;

public enum DiagnosticsSeverity
{
    Info,
    Warning,
    Error,
}

public enum FrameworkErrorCategory
{
    Configuration,
    Authorization,
    SchemaConflict,
    GraphTransientFailure,
    GraphPermanentFailure,
}

public sealed record DiagnosticsEvent(
    string OperationName,
    string OrganizationKey,
    string? SiteId,
    string? ListId,
    string? ModelName,
    TimeSpan Duration,
    DiagnosticsSeverity Severity,
    string Message,
    FrameworkErrorCategory? ErrorCategory = null);

public interface IDiagnosticsEmitter
{
    ValueTask EmitAsync(DiagnosticsEvent diagnosticsEvent, CancellationToken cancellationToken);
}

public sealed record GraphRequestMetric(
    string OperationName,
    string OrganizationKey,
    string? SiteId,
    string? ListId,
    TimeSpan Duration,
    bool Succeeded,
    FrameworkErrorCategory? ErrorCategory = null);

public sealed record ProvisioningDriftMetric(
    string OrganizationKey,
    string ListName,
    string ModelName,
    int ConflictCount,
    int BreakingOperationCount,
    int PendingOperationCount);

public sealed record MigrationOutcomeMetric(
    string OrganizationKey,
    string ListName,
    string FromVersion,
    string ToVersion,
    bool Succeeded,
    int ExecutedSteps,
    int FailedSteps);

public interface IMetricsEmitter
{
    ValueTask EmitGraphRequestAsync(GraphRequestMetric metric, CancellationToken cancellationToken);

    ValueTask EmitProvisioningDriftAsync(ProvisioningDriftMetric metric, CancellationToken cancellationToken);

    ValueTask EmitMigrationOutcomeAsync(MigrationOutcomeMetric metric, CancellationToken cancellationToken);
}
