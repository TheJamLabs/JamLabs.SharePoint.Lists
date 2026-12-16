namespace JamLabs.SharePoint.Lists.Graph;

public sealed record SharePointListItemDocument(
    string? ItemId,
    string? ETag,
    DateTimeOffset? Modified,
    IReadOnlyDictionary<string, object?> Fields);

/// <summary>The outcome of a framework PATCH: the response's own ETag (null when Graph sent none).</summary>
public sealed record GraphPatchResult(string? ETag);
