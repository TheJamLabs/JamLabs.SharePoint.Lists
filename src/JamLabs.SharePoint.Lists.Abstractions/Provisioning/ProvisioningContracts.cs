namespace JamLabs.SharePoint.Lists.Provisioning;

public enum ProvisioningExecutionMode
{
    ValidateOnly,
    ApplyNonBreaking,
    ApplyAllAllowed,

    /// <summary>
    /// Applies every allowed operation except column deletion: <c>DeleteColumn</c>
    /// operations are skipped (with a warning) and never executed, so reconciliation
    /// honours a no-delete rule while still reporting the drift (ADR-0009).
    /// </summary>
    ReconcileNoDelete,
}

public enum SharePointColumnType
{
    Text,
    MultilineText,
    Choice,
    Number,
    DateTime,
    Boolean,
    PersonOrGroup,
    Lookup,
}

public enum SchemaReconciliationOperationType
{
    CreateList,
    CreateColumn,
    UpdateColumn,
    DeleteColumn,
    NoOp,
    Conflict,
}

public enum ProvisioningOperationStatus
{
    NoOp,
    Skipped,
    Applied,
    Conflict,
    Failed,
}

public sealed record ColumnSchemaDefinition(
    string InternalName,
    SharePointColumnType ColumnType,
    bool Required = false,
    string? DefaultValue = null,
    IReadOnlyList<string>? Choices = null,
    bool IsIndexed = false,
    bool IsFilterable = false,
    bool IsSortable = false,
    bool IsUnique = false,
    bool? AllowMultipleSelection = null,
    string? LookupListId = null,
    string? LookupFieldInternalName = null,
    string? IndexPolicy = null,
    string? ContentTypeId = null);

public sealed record ListSchemaDefinition(
    string ListName,
    string ModelName,
    string? VersionStamp,
    IReadOnlyList<ColumnSchemaDefinition> Columns);

public sealed record ExistingColumnSchema(
    string InternalName,
    SharePointColumnType ColumnType,
    bool Required,
    string? DefaultValue,
    bool IsIndexed,
    bool IsUnique = false,
    bool? AllowMultipleSelection = null,
    string? LookupListId = null,
    string? LookupFieldInternalName = null,
    string? IndexPolicy = null,
    string? ContentTypeId = null,
    IReadOnlyList<string>? Choices = null);

public sealed record ExistingListSchema(
    string ListName,
    IReadOnlyList<ExistingColumnSchema> Columns);

public sealed record SchemaReconciliationOperation(
    string ListName,
    string? ColumnName,
    SchemaReconciliationOperationType OperationType,
    bool IsBreaking,
    bool IsAllowedInApplyNonBreaking,
    IReadOnlyDictionary<string, string?> Details);

public sealed record SchemaReconciliationPlan(
    ListSchemaDefinition DeclaredSchema,
    IReadOnlyList<SchemaReconciliationOperation> Operations,
    DateTimeOffset GeneratedAt);

public sealed record ProvisioningExecutionOutcome(
    ProvisioningOperationStatus Status,
    string? CorrelationId,
    string? Message = null);

public sealed record ProvisioningOperationResult(
    string ListName,
    string? ColumnName,
    SchemaReconciliationOperationType OperationType,
    ProvisioningOperationStatus Status,
    bool IsBreaking,
    string? Message,
    string? CorrelationId);

public sealed record ProvisioningResult(
    ProvisioningExecutionMode Mode,
    IReadOnlyList<ProvisioningOperationResult> Operations,
    IReadOnlyList<string> Warnings,
    IReadOnlyList<string> Errors);

public interface ISchemaInventoryProvider
{
    Task<ExistingListSchema?> GetCurrentSchemaAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true);
}

public interface ISchemaDiffEngine
{
    SchemaReconciliationPlan BuildPlan(ListSchemaDefinition declaredSchema, ExistingListSchema? currentSchema);
}

public interface IProvisioningOperationExecutor
{
    Task<ProvisioningExecutionOutcome> ExecuteAsync(
        string organizationKey,
        SchemaReconciliationOperation operation,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true);
}

public interface IProvisioningOrchestrator
{
    Task<SchemaReconciliationPlan> BuildPlanAsync(
        string organizationKey,
        ListSchemaDefinition declaredSchema,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true);

    Task<ProvisioningResult> ReconcileAsync(
        string organizationKey,
        ListSchemaDefinition declaredSchema,
        ProvisioningExecutionMode mode,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true);
}
