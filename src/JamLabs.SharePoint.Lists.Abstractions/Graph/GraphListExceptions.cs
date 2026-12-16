namespace JamLabs.SharePoint.Lists.Graph;

/// <summary>
/// The base type of the framework's typed Graph wire errors (Helpdesk §c2 parity). Every typed
/// wire error derives from <see cref="HttpRequestException"/> so existing consumers that catch
/// <see cref="HttpRequestException"/> keep working; the subclasses let callers discriminate
/// throttling and conflicts without parsing status codes.
/// </summary>
public class GraphRequestException : HttpRequestException
{
    public GraphRequestException(string message, System.Net.HttpStatusCode? statusCode = null, Exception? inner = null)
        : base(message, inner, statusCode)
    {
    }
}

/// <summary>
/// Graph answered 429 (TooManyRequests). <see cref="RetryAfterSeconds"/> is the parsed
/// <c>Retry-After</c> delta in seconds, or 0 when the header is absent or unparseable — the
/// caller waits it out, retries once, then surfaces the throttling (§c4).
/// </summary>
public sealed class GraphThrottledException : GraphRequestException
{
    public GraphThrottledException(int retryAfterSeconds, string message, Exception? inner = null)
        : base(message, System.Net.HttpStatusCode.TooManyRequests, inner)
    {
        RetryAfterSeconds = retryAfterSeconds;
    }

    public int RetryAfterSeconds { get; }
}

/// <summary>
/// A write guarded by <c>If-Match</c> was rejected with 412 (PreconditionFailed): the item was
/// modified by another process since it was read. The caller re-reads the item and retries.
/// </summary>
public sealed class GraphConflictException : GraphRequestException
{
    public GraphConflictException(string message, string? itemId = null, string? storedETag = null, Exception? inner = null)
        : base(message, System.Net.HttpStatusCode.PreconditionFailed, inner)
    {
        ItemId = itemId;
        StoredETag = storedETag;
    }

    public string? ItemId { get; }

    public string? StoredETag { get; }
}

/// <summary>
/// A point read found no item (404). Distinct from a generic failure so callers can map it to
/// their own not-found semantics without inspecting <see cref="HttpRequestException.StatusCode"/>.
/// </summary>
public sealed class GraphItemNotFoundException : GraphRequestException
{
    public GraphItemNotFoundException(string message, string? itemId = null, Exception? inner = null)
        : base(message, System.Net.HttpStatusCode.NotFound, inner)
    {
        ItemId = itemId;
    }

    public string? ItemId { get; }
}