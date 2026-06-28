using JamLabs.SharePoint.Lists.Permissions;

namespace JamLabs.SharePoint.Lists.Status;

public sealed record OperationalStatusSummary(
    string OrganizationKey,
    string ListScope,
    DateTimeOffset? LastReconcileAt,
    int DriftCount,
    PermissionStateOutcome? PermissionOutcome,
    string? MigrationVersion,
    bool? LastMigrationSucceeded,
    DateTimeOffset? LastMigrationAt);

public interface IOperationalStatusReporter
{
    Task<IReadOnlyList<OperationalStatusSummary>> GetStatusAsync(
        string organizationKey,
        CancellationToken cancellationToken);
}

public interface IOperationalStatusStore : IOperationalStatusReporter
{
    Task RecordProvisioningAsync(
        string organizationKey,
        string listScope,
        int driftCount,
        DateTimeOffset executedAt,
        CancellationToken cancellationToken);

    Task RecordPermissionAsync(
        string organizationKey,
        string listScope,
        PermissionStateOutcome outcome,
        DateTimeOffset checkedAt,
        CancellationToken cancellationToken);

    Task RecordMigrationAsync(
        string organizationKey,
        string listScope,
        string toVersion,
        bool succeeded,
        DateTimeOffset executedAt,
        CancellationToken cancellationToken);
}
