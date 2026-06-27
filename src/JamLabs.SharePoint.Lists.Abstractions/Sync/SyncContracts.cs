namespace JamLabs.SharePoint.Lists.Sync;

public enum SyncSide
{
    Left,
    Right,
}

public interface ISyncEndpoint<T>
{
    Task<IReadOnlyList<T>> GetAllAsync(CancellationToken cancellationToken);

    Task<T> UpsertAsync(T item, CancellationToken cancellationToken);

    Task DeleteAsync(T item, CancellationToken cancellationToken);
}

public sealed record SyncDifference<T>(string Key, T? Left, T? Right);

public sealed record SyncConflict<T>(string Key, T Left, T Right);

public sealed record ConflictResolution<T>(SyncSide Winner, T Resolved);

public interface IConflictResolver<T>
{
    ValueTask<ConflictResolution<T>> ResolveAsync(SyncConflict<T> conflict, CancellationToken cancellationToken);
}

public sealed record SyncOptions<T>(
    Func<T, string> KeySelector,
    Func<T, T, bool>? EqualityComparer = null,
    Func<T, DateTimeOffset?>? ModifiedSelector = null,
    bool MirrorLeftToRightMissingItems = true,
    bool MirrorRightToLeftMissingItems = true,
    bool DeleteFromLeftWhenMissingOnRight = false,
    bool DeleteFromRightWhenMissingOnLeft = false);

public sealed record SyncReport<T>(
    IReadOnlyList<SyncDifference<T>> AddedToLeft,
    IReadOnlyList<SyncDifference<T>> AddedToRight,
    IReadOnlyList<SyncDifference<T>> UpdatedLeft,
    IReadOnlyList<SyncDifference<T>> UpdatedRight,
    IReadOnlyList<SyncDifference<T>> DeletedFromLeft,
    IReadOnlyList<SyncDifference<T>> DeletedFromRight,
    IReadOnlyList<SyncConflict<T>> Conflicts);
