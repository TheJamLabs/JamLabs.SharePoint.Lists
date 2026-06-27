using JamLabs.SharePoint.Lists.Sync;

namespace JamLabs.SharePoint.Lists.Sync;

public sealed class SharePointSyncEngine
{
    public async Task<SyncReport<T>> SynchronizeAsync<T>(
        ISyncEndpoint<T> left,
        ISyncEndpoint<T> right,
        SyncOptions<T> options,
        IConflictResolver<T>? conflictResolver = null,
        CancellationToken cancellationToken = default)
    {
        ArgumentNullException.ThrowIfNull(left);
        ArgumentNullException.ThrowIfNull(right);
        ArgumentNullException.ThrowIfNull(options);

        var equalityComparer = options.EqualityComparer ?? EqualityComparer<T>.Default.Equals;
        conflictResolver ??= options.ModifiedSelector is null ? null : new LastWriterWinsConflictResolver<T>(options.ModifiedSelector);

        var leftItems = await left.GetAllAsync(cancellationToken).ConfigureAwait(false);
        var rightItems = await right.GetAllAsync(cancellationToken).ConfigureAwait(false);

        var leftMap = leftItems.ToDictionary(options.KeySelector, StringComparer.OrdinalIgnoreCase);
        var rightMap = rightItems.ToDictionary(options.KeySelector, StringComparer.OrdinalIgnoreCase);
        var keys = leftMap.Keys.Union(rightMap.Keys, StringComparer.OrdinalIgnoreCase).OrderBy(key => key, StringComparer.OrdinalIgnoreCase);

        var addedToLeft = new List<SyncDifference<T>>();
        var addedToRight = new List<SyncDifference<T>>();
        var updatedLeft = new List<SyncDifference<T>>();
        var updatedRight = new List<SyncDifference<T>>();
        var deletedFromLeft = new List<SyncDifference<T>>();
        var deletedFromRight = new List<SyncDifference<T>>();
        var conflicts = new List<SyncConflict<T>>();

        foreach (var key in keys)
        {
            cancellationToken.ThrowIfCancellationRequested();

            var hasLeft = leftMap.TryGetValue(key, out var leftItem);
            var hasRight = rightMap.TryGetValue(key, out var rightItem);

            if (hasLeft && hasRight)
            {
                if (equalityComparer(leftItem!, rightItem!))
                {
                    continue;
                }

                var conflict = new SyncConflict<T>(key, leftItem!, rightItem!);
                conflicts.Add(conflict);

                if (conflictResolver is null)
                {
                    continue;
                }

                var resolution = await conflictResolver.ResolveAsync(conflict, cancellationToken).ConfigureAwait(false);
                if (resolution.Winner == SyncSide.Left)
                {
                    await right.UpsertAsync(resolution.Resolved, cancellationToken).ConfigureAwait(false);
                    updatedRight.Add(new SyncDifference<T>(key, resolution.Resolved, rightItem));
                }
                else
                {
                    await left.UpsertAsync(resolution.Resolved, cancellationToken).ConfigureAwait(false);
                    updatedLeft.Add(new SyncDifference<T>(key, leftItem, resolution.Resolved));
                }

                continue;
            }

            if (hasLeft)
            {
                if (options.DeleteFromLeftWhenMissingOnRight)
                {
                    await left.DeleteAsync(leftItem!, cancellationToken).ConfigureAwait(false);
                    deletedFromLeft.Add(new SyncDifference<T>(key, leftItem, default));
                }
                else if (options.MirrorLeftToRightMissingItems)
                {
                    await right.UpsertAsync(leftItem!, cancellationToken).ConfigureAwait(false);
                    addedToRight.Add(new SyncDifference<T>(key, leftItem, default));
                }

                continue;
            }

            if (options.DeleteFromRightWhenMissingOnLeft)
            {
                await right.DeleteAsync(rightItem!, cancellationToken).ConfigureAwait(false);
                deletedFromRight.Add(new SyncDifference<T>(key, default, rightItem));
            }
            else if (options.MirrorRightToLeftMissingItems)
            {
                await left.UpsertAsync(rightItem!, cancellationToken).ConfigureAwait(false);
                addedToLeft.Add(new SyncDifference<T>(key, default, rightItem));
            }
        }

        return new SyncReport<T>(
            addedToLeft,
            addedToRight,
            updatedLeft,
            updatedRight,
            deletedFromLeft,
            deletedFromRight,
            conflicts);
    }
}
