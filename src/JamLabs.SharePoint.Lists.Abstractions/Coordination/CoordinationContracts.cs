namespace JamLabs.SharePoint.Lists.Coordination;

public sealed record DistributedLockRequest(
    string OrganizationKey,
    string ListScope,
    string OperationName,
    TimeSpan AcquireTimeout,
    TimeSpan RetryInterval);

public enum DistributedLockOutcome
{
    Acquired,
    Busy,
    TimedOut,
}

public interface IDistributedLockHandle : IAsyncDisposable
{
    DistributedLockOutcome Outcome { get; }

    string? OwnerId { get; }

    string? Message { get; }
}

public interface IDistributedLockProvider
{
    Task<IDistributedLockHandle> AcquireAsync(
        DistributedLockRequest request,
        CancellationToken cancellationToken);
}
