using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http.Resilience;

namespace JamLabs.SharePoint.Lists.Graph;

public static class GraphHttpClientResilienceExtensions
{
    public const string GraphHttpClientName = "JamLabs.SharePoint.Lists.Graph";

    /// <summary>
    /// Registers the named Graph HttpClient with the standard resilience handler
    /// (retry with exponential backoff and jitter, per-attempt and total timeouts,
    /// circuit breaker) using the <see cref="GraphResilienceDefaults"/> values.
    /// </summary>
    public static IHttpStandardResiliencePipelineBuilder AddStandardGraphResilienceHandler(this IServiceCollection services)
    {
        ArgumentNullException.ThrowIfNull(services);

        return services
            .AddHttpClient(GraphHttpClientName)
            .AddStandardResilienceHandler(GraphResilienceDefaults.Configure);
    }

    /// <summary>
    /// Registers the named Graph HttpClient with the standard resilience handler,
    /// letting the caller override individual values of <see cref="GraphResilienceDefaults"/>.
    /// </summary>
    public static IHttpStandardResiliencePipelineBuilder AddStandardGraphResilienceHandler(
        this IServiceCollection services,
        Action<HttpStandardResilienceOptions> configure)
    {
        ArgumentNullException.ThrowIfNull(services);
        ArgumentNullException.ThrowIfNull(configure);

        return services
            .AddHttpClient(GraphHttpClientName)
            .AddStandardResilienceHandler(options =>
            {
                GraphResilienceDefaults.Configure(options);
                configure(options);
            });
    }
}