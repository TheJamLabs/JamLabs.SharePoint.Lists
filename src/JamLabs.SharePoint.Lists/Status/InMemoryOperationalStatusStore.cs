using System.Collections.Concurrent;
using JamLabs.SharePoint.Lists.Permissions;
using JamLabs.SharePoint.Lists.Status;

namespace JamLabs.SharePoint.Lists.Status;

public sealed class InMemoryOperationalStatusStore : IOperationalStatusStore
{
    private readonly ConcurrentDictionary<string, OperationalStatusSummary> _summaries =
        new(StringComparer.OrdinalIgnoreCase);

    public Task<IReadOnlyList<OperationalStatusSummary>> GetStatusAsync(
        string organizationKey,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var statuses = _summaries.Values
            .Where(summary => string.Equals(summary.OrganizationKey, organizationKey, StringComparison.OrdinalIgnoreCase))
            .OrderBy(summary => summary.ListScope, StringComparer.OrdinalIgnoreCase)
            .ToArray();
        return Task.FromResult<IReadOnlyList<OperationalStatusSummary>>(statuses);
    }

    public Task RecordProvisioningAsync(
        string organizationKey,
        string listScope,
        int driftCount,
        DateTimeOffset executedAt,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        Upsert(
            organizationKey,
            listScope,
            current => current with
            {
                LastReconcileAt = executedAt,
                DriftCount = driftCount,
            });
        return Task.CompletedTask;
    }

    public Task RecordPermissionAsync(
        string organizationKey,
        string listScope,
        PermissionStateOutcome outcome,
        DateTimeOffset checkedAt,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        _ = checkedAt;
        Upsert(
            organizationKey,
            listScope,
            current => current with
            {
                PermissionOutcome = outcome,
            });
        return Task.CompletedTask;
    }

    public Task RecordMigrationAsync(
        string organizationKey,
        string listScope,
        string toVersion,
        bool succeeded,
        DateTimeOffset executedAt,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        Upsert(
            organizationKey,
            listScope,
            current => current with
            {
                MigrationVersion = toVersion,
                LastMigrationSucceeded = succeeded,
                LastMigrationAt = executedAt,
            });
        return Task.CompletedTask;
    }

    private void Upsert(
        string organizationKey,
        string listScope,
        Func<OperationalStatusSummary, OperationalStatusSummary> update)
    {
        if (string.IsNullOrWhiteSpace(organizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(organizationKey));
        }

        if (string.IsNullOrWhiteSpace(listScope))
        {
            throw new ArgumentException("List scope is required.", nameof(listScope));
        }

        var key = BuildKey(organizationKey, listScope);
        _summaries.AddOrUpdate(
            key,
            _ => update(new OperationalStatusSummary(
                organizationKey,
                listScope,
                LastReconcileAt: null,
                DriftCount: 0,
                PermissionOutcome: null,
                MigrationVersion: null,
                LastMigrationSucceeded: null,
                LastMigrationAt: null)),
            (_, current) => update(current));
    }

    private static string BuildKey(string organizationKey, string listScope)
    {
        return $"{organizationKey}|{listScope}";
    }
}
