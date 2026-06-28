using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Policies;

public interface INamingConventionPolicy
{
    string GetListName(string modelName);

    string GetColumnName(string modelName, string propertyName);
}

public interface IProvisioningConflictPolicy
{
    ValueTask<bool> AllowConflictOverrideAsync(
        SchemaReconciliationOperation operation,
        CancellationToken cancellationToken);
}
