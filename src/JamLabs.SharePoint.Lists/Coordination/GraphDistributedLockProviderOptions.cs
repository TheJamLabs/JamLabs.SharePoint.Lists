namespace JamLabs.SharePoint.Lists.Coordination;

public sealed class GraphDistributedLockProviderOptions
{
    public string LockListName { get; set; } = "JamLabsFrameworkLocks";

    public string ExpiresAtFieldName { get; set; } = "JamLabsExpiresAtUtc";

    public TimeSpan LeaseDuration { get; set; } = TimeSpan.FromMinutes(5);
}
