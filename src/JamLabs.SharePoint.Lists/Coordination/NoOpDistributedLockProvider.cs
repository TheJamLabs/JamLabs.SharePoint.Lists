using JamLabs.SharePoint.Lists.Coordination;

namespace JamLabs.SharePoint.Lists.Coordination;

public sealed class NoOpDistributedLockProvider : IDistributedLockProvider
{
    public Task<IDistributedLockHandle> AcquireAsync(
        DistributedLockRequest request,
        CancellationToken cancellationToken)
    {
        _ = request;
        cancellationToken.ThrowIfCancellationRequested();
        return Task.FromResult<IDistributedLockHandle>(new DistributedLockHandle(
            DistributedLockOutcome.Acquired,
            ownerId: "no-op"));
    }
}

internal sealed class DistributedLockHandle : IDistributedLockHandle
{
    private readonly Func<ValueTask>? _releaseAsync;

    public DistributedLockHandle(
        DistributedLockOutcome outcome,
        string? ownerId = null,
        string? message = null,
        Func<ValueTask>? releaseAsync = null)
    {
        Outcome = outcome;
        OwnerId = ownerId;
        Message = message;
        _releaseAsync = releaseAsync;
    }

    public DistributedLockOutcome Outcome { get; }

    public string? OwnerId { get; }

    public string? Message { get; }

    public ValueTask DisposeAsync()
    {
        return _releaseAsync is null
            ? ValueTask.CompletedTask
            : _releaseAsync();
    }
}
