using JamLabs.SharePoint.Lists.Migrations;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class MigrationPlanResolver : IMigrationPlanResolver
{
    private readonly IMigrationPlanRegistry _registry;

    public MigrationPlanResolver(IMigrationPlanRegistry registry)
    {
        _registry = registry;
    }

    public ResolvedMigrationPlan Resolve(
        string listName,
        string modelName,
        string? currentVersion,
        string targetVersion)
    {
        if (string.IsNullOrWhiteSpace(targetVersion))
        {
            throw new ArgumentException("Target version is required.", nameof(targetVersion));
        }

        var normalizedCurrent = NormalizeVersion(currentVersion);
        var normalizedTarget = NormalizeVersion(targetVersion);
        if (string.Equals(normalizedCurrent, normalizedTarget, StringComparison.OrdinalIgnoreCase))
        {
            return new ResolvedMigrationPlan(currentVersion, targetVersion, new[] { normalizedTarget }, Array.Empty<SchemaMigrationStep>());
        }

        var definitions = _registry.GetDefinitions(listName, modelName);
        var adjacency = definitions
            .GroupBy(definition => NormalizeVersion(definition.FromVersion), StringComparer.OrdinalIgnoreCase)
            .ToDictionary(
                group => group.Key,
                group => group
                    .OrderBy(item => NormalizeVersion(item.ToVersion), StringComparer.OrdinalIgnoreCase)
                    .ToArray(),
                StringComparer.OrdinalIgnoreCase);

        var start = normalizedCurrent;
        var queue = new Queue<PathNode>();
        queue.Enqueue(new PathNode(start, new List<MigrationPlanDefinition>(), new List<string> { start }));
        var visited = new HashSet<string>(StringComparer.OrdinalIgnoreCase) { start };

        while (queue.Count > 0)
        {
            var node = queue.Dequeue();
            if (string.Equals(node.Version, normalizedTarget, StringComparison.OrdinalIgnoreCase))
            {
                var steps = Flatten(node.Path);
                return new ResolvedMigrationPlan(currentVersion, targetVersion, node.VersionPath, steps);
            }

            if (!adjacency.TryGetValue(node.Version, out var edges))
            {
                continue;
            }

            foreach (var edge in edges)
            {
                var next = NormalizeVersion(edge.ToVersion);
                if (!visited.Add(next))
                {
                    continue;
                }

                var path = new List<MigrationPlanDefinition>(node.Path) { edge };
                var versionPath = new List<string>(node.VersionPath) { next };
                queue.Enqueue(new PathNode(next, path, versionPath));
            }
        }

        throw new InvalidOperationException(
            $"No migration path found for {listName}/{modelName} from '{currentVersion ?? "unversioned"}' to '{targetVersion}'.");
    }

    private static IReadOnlyList<SchemaMigrationStep> Flatten(IReadOnlyList<MigrationPlanDefinition> path)
    {
        var steps = new List<SchemaMigrationStep>();
        var order = 0;
        foreach (var edge in path)
        {
            foreach (var step in edge.Steps.OrderBy(item => item.Order))
            {
                order++;
                steps.Add(new SchemaMigrationStep(
                    $"{edge.FromVersion}->{edge.ToVersion}:{step.StepId}",
                    order,
                    step.Description,
                    step.IsDestructive,
                    step.ExecuteAsync));
            }
        }

        return steps;
    }

    private static string NormalizeVersion(string? version) =>
        string.IsNullOrWhiteSpace(version) ? "unversioned" : version.Trim();

    private sealed record PathNode(
        string Version,
        IReadOnlyList<MigrationPlanDefinition> Path,
        IReadOnlyList<string> VersionPath);
}
