using System.Net;
using System.Net.Http.Headers;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using Microsoft.Extensions.Http;
using Microsoft.Extensions.Http.Resilience;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class GraphResilienceTests
{
    [Fact]
    public async Task StandardResilienceHandler_retries_transient_5xx_then_succeeds()
    {
        var attempts = 0;
        var client = CreateResilientClient(_ =>
        {
            attempts++;
            return attempts < 3
                ? new HttpResponseMessage(HttpStatusCode.InternalServerError)
                : new HttpResponseMessage(HttpStatusCode.OK)
                {
                    Content = TestHelpers.CreateJsonContent("""{"value":[]}"""),
                };
        });

        var response = await client.GetAsync("https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items");

        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(3, attempts);
    }

    [Fact]
    public async Task StandardResilienceHandler_retries_429_honouring_retry_after_header()
    {
        var attempts = 0;
        var client = CreateResilientClient(_ =>
        {
            attempts++;
            if (attempts < 2)
            {
                var throttled = new HttpResponseMessage((HttpStatusCode)429)
                {
                    Content = TestHelpers.CreateJsonContent("""{"error":{"code":"throttled"}}"""),
                };
                throttled.Headers.RetryAfter = new RetryConditionHeaderValue(TimeSpan.FromMilliseconds(200));
                return throttled;
            }

            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{"value":[]}"""),
            };
        });

        var response = await client.GetAsync("https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items");

        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(2, attempts);
    }

    [Fact]
    public async Task StandardResilienceHandler_retries_transient_socket_faults()
    {
        var attempts = 0;
        var client = CreateResilientClient(_ =>
        {
            attempts++;
            if (attempts < 2)
            {
                throw new HttpRequestException("simulated socket fault");
            }

            return new HttpResponseMessage(HttpStatusCode.OK)
            {
                Content = TestHelpers.CreateJsonContent("""{"value":[]}"""),
            };
        });

        var response = await client.GetAsync("https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items");

        Assert.Equal(HttpStatusCode.OK, response.StatusCode);
        Assert.Equal(2, attempts);
    }

    [Fact]
    public async Task StandardResilienceHandler_does_not_retry_client_errors()
    {
        var attempts = 0;
        var client = CreateResilientClient(_ =>
        {
            attempts++;
            return new HttpResponseMessage(HttpStatusCode.NotFound)
            {
                Content = TestHelpers.CreateJsonContent("""{"error":{"code":"itemNotFound"}}"""),
            };
        });

        var response = await client.GetAsync("https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items/missing");

        Assert.Equal(HttpStatusCode.NotFound, response.StatusCode);
        Assert.Equal(1, attempts);
    }

    [Fact]
    public async Task StandardResilienceHandler_gives_up_after_max_attempts()
    {
        var attempts = 0;
        var client = CreateResilientClient(_ =>
        {
            attempts++;
            return new HttpResponseMessage(HttpStatusCode.ServiceUnavailable);
        });

        var response = await client.GetAsync("https://graph.microsoft.com/v1.0/sites/site-a/lists/list-a/items");

        Assert.Equal(HttpStatusCode.ServiceUnavailable, response.StatusCode);
        Assert.Equal(GraphResilienceDefaults.MaxRetryAttempts + 1, attempts);
    }

    [Fact]
    public void AddJamLabsSharePointLists_registers_graph_http_client_with_resilience()
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.TenantId = "tenant-a";
                options.ClientId = "client-a";
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.ClientSecret = "secret-a";
            }, isDefault: true);
        });

        using var provider = services.BuildServiceProvider();
        var httpClient = provider
            .GetRequiredService<IHttpClientFactory>()
            .CreateClient("JamLabs.SharePoint.Lists.Graph");

        Assert.NotNull(httpClient);
    }

    private static HttpClient CreateResilientClient(Func<HttpRequestMessage, HttpResponseMessage> handler)
    {
        var services = new ServiceCollection();
        services.AddLogging();
        services.AddStandardGraphResilienceHandler(options =>
        {
            options.Retry.Delay = TimeSpan.FromMilliseconds(10);
        });
        services.Configure<HttpClientFactoryOptions>(
            GraphHttpClientResilienceExtensions.GraphHttpClientName,
            options => options.HttpMessageHandlerBuilderActions.Add(builder =>
                builder.PrimaryHandler = new StubHttpMessageHandler(handler)));

        return services
            .BuildServiceProvider()
            .GetRequiredService<IHttpClientFactory>()
            .CreateClient("JamLabs.SharePoint.Lists.Graph");
    }
}