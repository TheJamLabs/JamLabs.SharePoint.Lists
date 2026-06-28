using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Provisioning;

public sealed class ThrowingProvisioningOperationExecutor : IProvisioningOperationExecutor
{
    public Task<ProvisioningExecutionOutcome> ExecuteAsync(
        string organizationKey,
        SchemaReconciliationOperation operation,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true)
    {
        _ = organizationKey;
        _ = listId;
        _ = enableNameFallback;
        cancellationToken.ThrowIfCancellationRequested();

        throw new InvalidOperationException(
            $"No provisioning execution adapter is configured for '{operation.OperationType}' on '{operation.ListName}/{operation.ColumnName}'.");
    }
}
