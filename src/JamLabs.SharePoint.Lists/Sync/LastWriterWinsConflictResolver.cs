using JamLabs.SharePoint.Lists.Sync;

namespace JamLabs.SharePoint.Lists.Sync;

public sealed class LastWriterWinsConflictResolver<T> : IConflictResolver<T>
{
    private readonly Func<T, DateTimeOffset?> _modifiedSelector;

    public LastWriterWinsConflictResolver(Func<T, DateTimeOffset?> modifiedSelector)
    {
        _modifiedSelector = modifiedSelector ?? throw new ArgumentNullException(nameof(modifiedSelector));
    }

    public ValueTask<ConflictResolution<T>> ResolveAsync(SyncConflict<T> conflict, CancellationToken cancellationToken)
    {
        cancellationToken.ThrowIfCancellationRequested();

        var leftModified = _modifiedSelector(conflict.Left);
        var rightModified = _modifiedSelector(conflict.Right);

        if (leftModified is null && rightModified is null)
        {
            return ValueTask.FromResult(new ConflictResolution<T>(SyncSide.Left, conflict.Left));
        }

        if (rightModified is null || leftModified >= rightModified)
        {
            return ValueTask.FromResult(new ConflictResolution<T>(SyncSide.Left, conflict.Left));
        }

        return ValueTask.FromResult(new ConflictResolution<T>(SyncSide.Right, conflict.Right));
    }
}
