namespace JamLabs.SharePoint.Lists.Migrations;

public sealed class GraphMigrationHistoryStoreOptions
{
    public string? HistoryListId { get; set; }

    public string HistoryListName { get; set; } = "JamLabsMigrationHistory";

    public MigrationHistoryRetentionPolicy RetentionPolicy { get; set; } = new();
}
