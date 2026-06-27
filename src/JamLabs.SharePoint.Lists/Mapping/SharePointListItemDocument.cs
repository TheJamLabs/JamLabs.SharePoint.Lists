namespace JamLabs.SharePoint.Lists.Mapping;

public sealed record SharePointListItemDocument(
    string? ItemId,
    string? ETag,
    DateTimeOffset? Modified,
    IReadOnlyDictionary<string, object?> Fields);
