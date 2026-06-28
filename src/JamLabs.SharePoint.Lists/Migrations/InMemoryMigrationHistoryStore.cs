using System.Collections.Concurrent;
using JamLabs.SharePoint.Lists.Migrations;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class InMemoryMigrationHistoryStore : IMigrationHistoryStore
{
    private readonly ConcurrentDictionary<string, List<MigrationHistoryEntry>> _entries = new(StringComparer.OrdinalIgnoreCase);

    public Task<IReadOnlyList<MigrationHistoryEntry>> GetHistoryAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var key = BuildKey(organizationKey, listName);
        if (!_entries.TryGetValue(key, out var entries))
        {
            return Task.FromResult<IReadOnlyList<MigrationHistoryEntry>>(Array.Empty<MigrationHistoryEntry>());
        }

        lock (entries)
        {
            return Task.FromResult<IReadOnlyList<MigrationHistoryEntry>>(entries.ToArray());
        }
    }

    public Task<MigrationHistoryEntry?> GetLatestSuccessfulAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var key = BuildKey(organizationKey, listName);
        if (!_entries.TryGetValue(key, out var entries))
        {
            return Task.FromResult<MigrationHistoryEntry?>(null);
        }

        lock (entries)
        {
            var latest = entries
                .Where(entry => entry.Succeeded)
                .OrderByDescending(entry => entry.ExecutedAt)
                .FirstOrDefault();
            return Task.FromResult(latest);
        }
    }

    public Task AppendAsync(MigrationHistoryEntry entry, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();
        var key = BuildKey(entry.OrganizationKey, entry.ListName);
        var list = _entries.GetOrAdd(key, _ => new List<MigrationHistoryEntry>());
        lock (list)
        {
            list.Add(entry);
        }

        return Task.CompletedTask;
    }

    private static string BuildKey(string organizationKey, string listName) => $"{organizationKey}::{listName}";
}
