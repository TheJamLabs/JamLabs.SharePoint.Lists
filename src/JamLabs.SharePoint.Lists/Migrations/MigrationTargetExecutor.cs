using JamLabs.SharePoint.Lists.Migrations;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class MigrationTargetExecutor : IMigrationTargetExecutor
{
    private readonly IMigrationHistoryStore _historyStore;
    private readonly IMigrationPlanResolver _planResolver;
    private readonly IMigrationExecutor _migrationExecutor;

    public MigrationTargetExecutor(
        IMigrationHistoryStore historyStore,
        IMigrationPlanResolver planResolver,
        IMigrationExecutor migrationExecutor)
    {
        _historyStore = historyStore;
        _planResolver = planResolver;
        _migrationExecutor = migrationExecutor;
    }

    public async Task<MigrationExecutionResult> ExecuteToTargetAsync(
        string organizationKey,
        string listName,
        string modelName,
        string targetVersion,
        CancellationToken cancellationToken)
    {
        var latest = await _historyStore
            .GetLatestSuccessfulAsync(organizationKey, listName, cancellationToken)
            .ConfigureAwait(false);
        var currentVersion = latest?.ToVersion;
        var resolved = _planResolver.Resolve(listName, modelName, currentVersion, targetVersion);
        var context = new SchemaMigrationContext(
            organizationKey,
            listName,
            modelName,
            currentVersion,
            targetVersion);

        return await _migrationExecutor
            .ExecuteAsync(context, resolved.Steps, cancellationToken)
            .ConfigureAwait(false);
    }
}
