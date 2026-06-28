using System.Security.Cryptography;
using System.Text;
using JamLabs.SharePoint.Lists.Coordination;

namespace JamLabs.SharePoint.Lists.Coordination;

public sealed class FileDistributedLockProvider : IDistributedLockProvider
{
    private readonly FileDistributedLockProviderOptions _options;

    public FileDistributedLockProvider(FileDistributedLockProviderOptions options)
    {
        _options = options;
    }

    public async Task<IDistributedLockHandle> AcquireAsync(
        DistributedLockRequest request,
        CancellationToken cancellationToken)
    {
        ArgumentNullException.ThrowIfNull(request);
        if (string.IsNullOrWhiteSpace(request.OrganizationKey))
        {
            throw new ArgumentException("Organization key is required.", nameof(request));
        }

        if (string.IsNullOrWhiteSpace(request.ListScope))
        {
            throw new ArgumentException("List scope is required.", nameof(request));
        }

        if (string.IsNullOrWhiteSpace(request.OperationName))
        {
            throw new ArgumentException("Operation name is required.", nameof(request));
        }

        if (request.AcquireTimeout < TimeSpan.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(request), "Acquire timeout cannot be negative.");
        }

        if (request.RetryInterval <= TimeSpan.Zero)
        {
            throw new ArgumentOutOfRangeException(nameof(request), "Retry interval must be greater than zero.");
        }

        var ownerId = $"{Environment.MachineName}:{Environment.ProcessId}:{Guid.NewGuid():N}";
        Directory.CreateDirectory(_options.LockDirectoryPath);
        var lockPath = Path.Combine(_options.LockDirectoryPath, $"{ComputeKey(request)}.lck");
        var deadline = DateTimeOffset.UtcNow + request.AcquireTimeout;

        while (true)
        {
            cancellationToken.ThrowIfCancellationRequested();
            try
            {
                var stream = new FileStream(
                    lockPath,
                    FileMode.OpenOrCreate,
                    FileAccess.ReadWrite,
                    FileShare.None);
                await WriteOwnerAsync(stream, ownerId, cancellationToken).ConfigureAwait(false);
                return new DistributedLockHandle(
                    DistributedLockOutcome.Acquired,
                    ownerId,
                    releaseAsync: async () =>
                    {
                        stream.Dispose();
                        TryDelete(lockPath);
                        await ValueTask.CompletedTask;
                    });
            }
            catch (IOException)
            {
                if (DateTimeOffset.UtcNow >= deadline)
                {
                    return new DistributedLockHandle(
                        DistributedLockOutcome.TimedOut,
                        ownerId,
                        "File lock acquisition timed out.");
                }

                await Task.Delay(request.RetryInterval, cancellationToken).ConfigureAwait(false);
            }
        }
    }

    private static async Task WriteOwnerAsync(
        FileStream stream,
        string ownerId,
        CancellationToken cancellationToken)
    {
        stream.SetLength(0);
        var buffer = Encoding.UTF8.GetBytes(ownerId);
        await stream.WriteAsync(buffer.AsMemory(0, buffer.Length), cancellationToken).ConfigureAwait(false);
        await stream.FlushAsync(cancellationToken).ConfigureAwait(false);
    }

    private static void TryDelete(string path)
    {
        try
        {
            if (File.Exists(path))
            {
                File.Delete(path);
            }
        }
        catch (IOException)
        {
        }
    }

    private static string ComputeKey(DistributedLockRequest request)
    {
        using var sha = SHA256.Create();
        var raw = $"{request.OrganizationKey}|{request.ListScope}|{request.OperationName}";
        var hash = sha.ComputeHash(Encoding.UTF8.GetBytes(raw));
        return Convert.ToHexString(hash).ToLowerInvariant();
    }
}
