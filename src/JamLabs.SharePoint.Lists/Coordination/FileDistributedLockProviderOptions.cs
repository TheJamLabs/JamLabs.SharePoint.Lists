namespace JamLabs.SharePoint.Lists.Coordination;

public sealed class FileDistributedLockProviderOptions
{
    public string LockDirectoryPath { get; set; } = Path.Combine(
        Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData),
        "JamLabs",
        "SharePointLists",
        "locks");
}
