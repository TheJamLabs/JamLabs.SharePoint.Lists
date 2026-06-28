namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class FileMigrationHistoryStoreOptions
{
    public string FilePath { get; set; } =
        Path.Combine(AppContext.BaseDirectory, "jamlabs-sharepoint-migration-history.json");

    public MigrationHistoryRetentionPolicy RetentionPolicy { get; set; } = new();
}
