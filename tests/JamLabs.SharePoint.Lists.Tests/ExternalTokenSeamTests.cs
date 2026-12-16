using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Options;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class ExternalTokenSeamTests
{
    [Fact]
    public void Validator_waives_credential_fields_in_external_token_mode()
    {
        var validator = new JamLabs.SharePoint.Lists.Validation.SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            SiteId = "site",
            ListId = "list",
            TokensSuppliedExternally = true,
            // TenantId/ClientId intentionally empty; no credential configured.
        };

        var result = validator.Validate(name: null, options);

        Assert.True(result.Succeeded);
    }

    [Fact]
    public void Validator_still_requires_resource_fields_in_external_token_mode()
    {
        var validator = new JamLabs.SharePoint.Lists.Validation.SharePointListOptionsValidator();
        var options = new SharePointListOptions
        {
            TokensSuppliedExternally = true,
            // SiteId/ListId intentionally empty.
        };

        var result = validator.Validate(name: null, options);

        Assert.False(result.Succeeded);
        Assert.Contains(result.Failures!, failure => failure.Contains("SiteId", StringComparison.Ordinal));
        Assert.Contains(result.Failures!, failure => failure.Contains("ListId", StringComparison.Ordinal));
    }

    [Fact]
    public async Task Default_provider_with_flag_and_no_credential_fails_naming_the_remedy()
    {
        var options = new SharePointListOptions
        {
            SiteId = "site",
            ListId = "list",
            TokensSuppliedExternally = true,
        };

        var provider = new GraphAccessTokenProvider(options);

        var ex = await Assert.ThrowsAsync<InvalidOperationException>(
            () => provider.GetAccessTokenAsync(CancellationToken.None));
        Assert.Contains("UseExternalGraphAccessTokenProvider", ex.Message, StringComparison.Ordinal);
    }

    [Fact]
    public async Task External_provider_bridge_delegates_token_acquisition()
    {
        var options = new SharePointListOptions
        {
            SiteId = "site",
            ListId = "list",
            TokensSuppliedExternally = true,
        };

        var bridge = new ExternalGraphAccessTokenProvider(options, new StubGraphAccessTokenProvider());

        var token = await bridge.GetAccessTokenAsync(CancellationToken.None);

        Assert.Equal("token", token);
    }

    [Fact]
    public void External_provider_bridge_requires_the_flag()
    {
        var options = new SharePointListOptions
        {
            SiteId = "site",
            ListId = "list",
            // TokensSuppliedExternally intentionally false.
        };

        Assert.Throws<ArgumentException>(
            () => new ExternalGraphAccessTokenProvider(options, new StubGraphAccessTokenProvider()));
    }

    [Fact]
    public async Task Di_seam_routes_tokens_through_the_registered_external_provider()
    {
        var services = new Microsoft.Extensions.DependencyInjection.ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.TokensSuppliedExternally = true;
            }, isDefault: true);
        })
        .UseExternalGraphAccessTokenProvider(_ => new StubGraphAccessTokenProvider());

        using var provider = services.BuildServiceProvider();
        var tokenFactory = provider.GetRequiredService<IGraphAccessTokenProviderFactory>();

        var tokenProvider = tokenFactory.Create("org-a");
        var token = await tokenProvider.GetAccessTokenAsync(CancellationToken.None);

        Assert.Equal("token", token);
    }

    [Fact]
    public void Di_without_external_provider_fails_naming_the_remedy()
    {
        var services = new Microsoft.Extensions.DependencyInjection.ServiceCollection();
        services.AddLogging();
        services.AddJamLabsSharePointLists(builder =>
        {
            builder.AddOrganization("org-a", options =>
            {
                options.SiteId = "site-a";
                options.ListId = "list-a";
                options.TokensSuppliedExternally = true;
            }, isDefault: true);
        });

        using var provider = services.BuildServiceProvider();
        var tokenFactory = provider.GetRequiredService<IGraphAccessTokenProviderFactory>();

        var ex = Assert.Throws<InvalidOperationException>(() => tokenFactory.Create("org-a"));
        Assert.Contains("UseExternalGraphAccessTokenProvider", ex.Message, StringComparison.Ordinal);
    }
}