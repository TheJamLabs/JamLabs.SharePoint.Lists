using JamLabs.SharePoint.Lists.Migrations;

namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class DenyDestructiveMigrationApprovalPolicy : IMigrationApprovalPolicy
{
    public ValueTask<bool> ApproveAsync(
        SchemaMigrationContext context,
        SchemaMigrationStep step,
        CancellationToken cancellationToken)
    {
        _ = context;
        cancellationToken.ThrowIfCancellationRequested();
        return ValueTask.FromResult(!step.IsDestructive);
    }
}
