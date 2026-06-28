using System.Text.Json;
using JamLabs.SharePoint.Lists.Migrations;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class FileMigrationHistoryStore : IMigrationHistoryStore
{
    private static readonly JsonSerializerOptions SerializerOptions = new(JsonSerializerDefaults.Web);
    private readonly SemaphoreSlim _gate = new(1, 1);
    private readonly FileMigrationHistoryStoreOptions _options;

    public FileMigrationHistoryStore(FileMigrationHistoryStoreOptions options)
    {
        _options = options ?? throw new ArgumentNullException(nameof(options));
    }

    public async Task<IReadOnlyList<MigrationHistoryEntry>> GetHistoryAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            var allEntries = await ReadEntriesAsync(cancellationToken).ConfigureAwait(false);
            return allEntries
                .Where(entry =>
                    string.Equals(entry.OrganizationKey, organizationKey, StringComparison.OrdinalIgnoreCase) &&
                    string.Equals(entry.ListName, listName, StringComparison.OrdinalIgnoreCase))
                .OrderBy(entry => entry.ExecutedAt)
                .ToArray();
        }
        finally
        {
            _gate.Release();
        }
    }

    public async Task<MigrationHistoryEntry?> GetLatestSuccessfulAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        var history = await GetHistoryAsync(organizationKey, listName, cancellationToken).ConfigureAwait(false);
        return history
            .Where(entry => entry.Succeeded)
            .OrderByDescending(entry => entry.ExecutedAt)
            .FirstOrDefault();
    }

    public async Task AppendAsync(MigrationHistoryEntry entry, CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(entry);

        await _gate.WaitAsync(cancellationToken).ConfigureAwait(false);
        try
        {
            var allEntries = await ReadEntriesAsync(cancellationToken).ConfigureAwait(false);
            allEntries.Add(entry);
            var pruned = ApplyRetention(allEntries);
            await WriteEntriesAsync(pruned, cancellationToken).ConfigureAwait(false);
        }
        finally
        {
            _gate.Release();
        }
    }

    private IReadOnlyList<MigrationHistoryEntry> ApplyRetention(IReadOnlyList<MigrationHistoryEntry> entries)
    {
        var retention = _options.RetentionPolicy;
        if (retention.MaxEntriesPerScope <= 0 && retention.MaxAgeDays is null)
        {
            return entries;
        }

        var threshold = retention.MaxAgeDays is null
            ? (DateTimeOffset?)null
            : DateTimeOffset.UtcNow.AddDays(-retention.MaxAgeDays.Value);

        var retained = new List<MigrationHistoryEntry>();
        foreach (var group in entries
                     .GroupBy(item => $"{item.OrganizationKey}::{item.ListName}", StringComparer.OrdinalIgnoreCase))
        {
            var ordered = group
                .OrderByDescending(item => item.ExecutedAt)
                .ToList();
            if (threshold is not null)
            {
                ordered = ordered
                    .Where(item => item.ExecutedAt >= threshold.Value)
                    .ToList();
            }

            if (retention.MaxEntriesPerScope > 0)
            {
                ordered = ordered.Take(retention.MaxEntriesPerScope).ToList();
            }

            retained.AddRange(ordered);
        }

        return retained
            .OrderBy(item => item.ExecutedAt)
            .ToArray();
    }

    private async Task<List<MigrationHistoryEntry>> ReadEntriesAsync(CancellationToken cancellationToken)
    {
        var filePath = _options.FilePath;
        var directory = Path.GetDirectoryName(filePath);
        if (!string.IsNullOrWhiteSpace(directory))
        {
            Directory.CreateDirectory(directory);
        }

        if (!File.Exists(filePath))
        {
            return new List<MigrationHistoryEntry>();
        }

        try
        {
            var json = await File.ReadAllTextAsync(filePath, cancellationToken).ConfigureAwait(false);
            if (string.IsNullOrWhiteSpace(json))
            {
                return new List<MigrationHistoryEntry>();
            }

            return JsonSerializer.Deserialize<List<MigrationHistoryEntry>>(json, SerializerOptions)
                ?? new List<MigrationHistoryEntry>();
        }
        catch (JsonException)
        {
            var corruptPath = $"{filePath}.corrupt-{DateTimeOffset.UtcNow:yyyyMMddHHmmss}";
            File.Copy(filePath, corruptPath, overwrite: true);
            return new List<MigrationHistoryEntry>();
        }
    }

    private async Task WriteEntriesAsync(IReadOnlyList<MigrationHistoryEntry> entries, CancellationToken cancellationToken)
    {
        var filePath = _options.FilePath;
        var json = JsonSerializer.Serialize(entries, SerializerOptions);
        await File.WriteAllTextAsync(filePath, json, cancellationToken).ConfigureAwait(false);
    }
}
