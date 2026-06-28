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

public interface IPermissionValidator
{
    Task<IReadOnlyList<PermissionStateResult>> ValidateAsync(
        string organizationKey,
        PermissionValidationMode mode,
        CancellationToken cancellationToken);
}
