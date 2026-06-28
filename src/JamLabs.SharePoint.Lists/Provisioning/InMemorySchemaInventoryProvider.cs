using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Provisioning;

public sealed class InMemorySchemaInventoryProvider : ISchemaInventoryProvider
{
    public Task<ExistingListSchema?> GetCurrentSchemaAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken)
    {
        _ = organizationKey;
        _ = listName;
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult<ExistingListSchema?>(null);
    }
}
