using Microsoft.Extensions.Http.Resilience;
using Polly;

namespace JamLabs.SharePoint.Lists.Graph;

/// <summary>
/// The tunable defaults applied to the standard resilience handler on the named
/// Graph HttpClient (ADR-0007). Callers may override any value by passing a
/// configuration action to <c>AddStandardGraphResilienceHandler</c>.
/// </summary>
public static class GraphResilienceDefaults
{
    /// <summary>Maximum retry attempts after the initial call (excludes the first attempt).</summary>
    public const int MaxRetryAttempts = 3;

    /// <summary>Base delay between retries; actual delay grows exponentially with jitter.</summary>
    public static readonly TimeSpan BaseDelay = TimeSpan.FromSeconds(1);

    /// <summary>Per-attempt timeout.</summary>
    public static readonly TimeSpan AttemptTimeout = TimeSpan.FromSeconds(10);

    /// <summary>Total timeout covering all attempts of one request.</summary>
    public static readonly TimeSpan TotalRequestTimeout = TimeSpan.FromSeconds(30);

    /// <summary>Circuit breaker failure ratio that opens the breaker.</summary>
    public const double CircuitBreakerFailureRatio = 0.3;

    /// <summary>Minimum sampled outcomes before the circuit breaker can trip.</summary>
    public const int CircuitBreakerMinimumThroughput = 10;

    /// <summary>Duration the circuit breaker stays open before probing again.</summary>
    public static readonly TimeSpan CircuitBreakerSamplingDuration = TimeSpan.FromSeconds(30);

    internal static void Configure(HttpStandardResilienceOptions options)
    {
        ArgumentNullException.ThrowIfNull(options);

        options.Retry.MaxRetryAttempts = MaxRetryAttempts;
        options.Retry.BackoffType = DelayBackoffType.Exponential;
        options.Retry.Delay = BaseDelay;
        options.Retry.UseJitter = true;
        options.AttemptTimeout.Timeout = AttemptTimeout;
        options.TotalRequestTimeout.Timeout = TotalRequestTimeout;
        options.CircuitBreaker.FailureRatio = CircuitBreakerFailureRatio;
        options.CircuitBreaker.MinimumThroughput = CircuitBreakerMinimumThroughput;
        options.CircuitBreaker.SamplingDuration = CircuitBreakerSamplingDuration;
    }
}