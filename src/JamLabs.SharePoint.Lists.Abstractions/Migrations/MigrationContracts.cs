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

public interface IMigrationHistoryStore
{
    Task<IReadOnlyList<MigrationHistoryEntry>> GetHistoryAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken);

    Task AppendAsync(MigrationHistoryEntry entry, CancellationToken cancellationToken);
}
