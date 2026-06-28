using System.Collections.Concurrent;
using JamLabs.SharePoint.Lists.Migrations;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class InMemoryMigrationPlanRegistry : IMigrationPlanRegistry
{
    private readonly ConcurrentDictionary<string, List<MigrationPlanDefinition>> _definitions = new(StringComparer.OrdinalIgnoreCase);

    public void Register(MigrationPlanDefinition definition)
    {
        ArgumentNullException.ThrowIfNull(definition);

        if (string.IsNullOrWhiteSpace(definition.ListName) ||
            string.IsNullOrWhiteSpace(definition.ModelName) ||
            string.IsNullOrWhiteSpace(definition.FromVersion) ||
            string.IsNullOrWhiteSpace(definition.ToVersion))
        {
            throw new ArgumentException("Migration plan definition requires list/model/from/to versions.");
        }

        var key = BuildScopeKey(definition.ListName, definition.ModelName);
        var list = _definitions.GetOrAdd(key, _ => new List<MigrationPlanDefinition>());
        lock (list)
        {
            var duplicate = list.Any(item =>
                string.Equals(item.FromVersion, definition.FromVersion, StringComparison.OrdinalIgnoreCase) &&
                string.Equals(item.ToVersion, definition.ToVersion, StringComparison.OrdinalIgnoreCase));
            if (duplicate)
            {
                throw new InvalidOperationException(
                    $"Duplicate migration edge '{definition.FromVersion}->{definition.ToVersion}' for {definition.ListName}/{definition.ModelName}.");
            }

            list.Add(definition);
        }
    }

    public IReadOnlyList<MigrationPlanDefinition> GetDefinitions(string listName, string modelName)
    {
        var key = BuildScopeKey(listName, modelName);
        if (!_definitions.TryGetValue(key, out var list))
        {
            return Array.Empty<MigrationPlanDefinition>();
        }

        lock (list)
        {
            return list.ToArray();
        }
    }

    private static string BuildScopeKey(string listName, string modelName) => $"{listName}::{modelName}";
}
