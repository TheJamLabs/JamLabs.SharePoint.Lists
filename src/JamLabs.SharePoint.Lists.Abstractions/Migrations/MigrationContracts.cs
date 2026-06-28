namespace JamLabs.SharePoint.Lists.Migrations;

public sealed record SchemaMigrationContext(
    string OrganizationKey,
    string ListName,
    string ModelName,
    string? CurrentVersion,
    string TargetVersion);

public sealed record SchemaVersionMetadata(
    string OrganizationKey,
    string ListName,
    string ModelName,
    string VersionStamp,
    DateTimeOffset UpdatedAt);

public sealed record SchemaMigrationStep(
    string StepId,
    int Order,
    string Description,
    bool IsDestructive,
    Func<CancellationToken, Task> ExecuteAsync);

public sealed record MigrationStepResult(
    string StepId,
    int Order,
    bool Succeeded,
    bool IsDestructive,
    string? Message);

public sealed record MigrationHistoryEntry(
    string OrganizationKey,
    string ListName,
    string ModelName,
    string? FromVersion,
    string ToVersion,
    DateTimeOffset ExecutedAt,
    bool Succeeded,
    IReadOnlyList<MigrationStepResult> Steps,
    IReadOnlyList<string> Warnings,
    IReadOnlyList<string> Errors,
    string RollbackGuidance);

public sealed record MigrationExecutionResult(
    string OrganizationKey,
    string ListName,
    string FromVersion,
    string ToVersion,
    bool Succeeded,
    IReadOnlyList<MigrationStepResult> Steps,
    string RollbackGuidance,
    IReadOnlyList<string> Warnings,
    IReadOnlyList<string> Errors);

public sealed record MigrationHistoryRetentionPolicy(
    int MaxEntriesPerScope = 500,
    int? MaxAgeDays = null);

public sealed record MigrationPlanDefinition(
    string ListName,
    string ModelName,
    string FromVersion,
    string ToVersion,
    IReadOnlyList<SchemaMigrationStep> Steps);

public sealed record ResolvedMigrationPlan(
    string? CurrentVersion,
    string TargetVersion,
    IReadOnlyList<string> VersionPath,
    IReadOnlyList<SchemaMigrationStep> Steps);

public interface IMigrationApprovalPolicy
{
    ValueTask<bool> ApproveAsync(
        SchemaMigrationContext context,
        SchemaMigrationStep step,
        CancellationToken cancellationToken);
}

public interface IMigrationExecutor
{
    Task<MigrationExecutionResult> ExecuteAsync(
        SchemaMigrationContext context,
        IReadOnlyList<SchemaMigrationStep> steps,
        CancellationToken cancellationToken);
}

public interface IMigrationPlanRegistry
{
    void Register(MigrationPlanDefinition definition);

    IReadOnlyList<MigrationPlanDefinition> GetDefinitions(string listName, string modelName);
}

public interface IMigrationPlanResolver
{
    ResolvedMigrationPlan Resolve(
        string listName,
        string modelName,
        string? currentVersion,
        string targetVersion);
}

public interface IMigrationTargetExecutor
{
    Task<MigrationExecutionResult> ExecuteToTargetAsync(
        string organizationKey,
        string listName,
        string modelName,
        string targetVersion,
        CancellationToken cancellationToken);
}

public interface IMigrationHistoryStore
{
    Task<IReadOnlyList<MigrationHistoryEntry>> GetHistoryAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken);

    Task<MigrationHistoryEntry?> GetLatestSuccessfulAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken);

    Task AppendAsync(MigrationHistoryEntry entry, CancellationToken cancellationToken);
}
