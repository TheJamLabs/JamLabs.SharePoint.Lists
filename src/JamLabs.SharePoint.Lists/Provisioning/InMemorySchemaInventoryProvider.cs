using JamLabs.SharePoint.Lists.Provisioning;

namespace JamLabs.SharePoint.Lists.Provisioning;

public sealed class InMemorySchemaInventoryProvider : ISchemaInventoryProvider
{
    public Task<ExistingListSchema?> GetCurrentSchemaAsync(
        string organizationKey,
        string listName,
        CancellationToken cancellationToken,
        string? listId = null,
        bool enableNameFallback = true)
    {
        _ = organizationKey;
        _ = listName;
        _ = listId;
        _ = enableNameFallback;
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult<ExistingListSchema?>(null);
    }
}
