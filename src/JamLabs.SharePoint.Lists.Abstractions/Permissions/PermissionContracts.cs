namespace JamLabs.SharePoint.Lists.Permissions;

public enum PermissionValidationMode
{
    ReadOnlyValidation,
    ApplyAndValidate,
}

public enum PermissionStateOutcome
{
    Granted,
    Missing,
    Partial,
    Conflict,
}

public sealed record PermissionStateResult(
    string Scope,
    PermissionStateOutcome Outcome,
    string? Message = null);

public sealed record PermissionValidationTarget(
    string ListId,
    string? ModelType = null);

public sealed record AggregatePermissionValidationResult(
    string ListId,
    string? ModelType,
    PermissionStateOutcome Outcome,
    IReadOnlyList<PermissionStateResult> Checks);

public interface IPermissionValidator
{
    Task<IReadOnlyList<PermissionStateResult>> ValidateAsync(
        string organizationKey,
        PermissionValidationMode mode,
        CancellationToken cancellationToken);
}

public interface IAggregatePermissionValidator
{
    Task<IReadOnlyList<AggregatePermissionValidationResult>> ValidateAllAsync(
        string organizationKey,
        PermissionValidationMode mode,
        IReadOnlyList<PermissionValidationTarget>? explicitTargets,
        CancellationToken cancellationToken);
}
