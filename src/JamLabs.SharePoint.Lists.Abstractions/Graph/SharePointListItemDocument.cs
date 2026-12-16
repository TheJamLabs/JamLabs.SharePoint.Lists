namespace JamLabs.SharePoint.Lists.Graph;

public sealed record SharePointListItemDocument(
    string? ItemId,
    string? ETag,
    DateTimeOffset? Modified,
    IReadOnlyDictionary<string, object?> Fields);
