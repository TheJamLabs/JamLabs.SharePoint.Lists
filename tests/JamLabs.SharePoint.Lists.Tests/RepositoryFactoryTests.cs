using System.Net;
using System.Text;
using Microsoft.Extensions.DependencyInjection;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Coordination;
using JamLabs.SharePoint.Lists.Diagnostics;
using JamLabs.SharePoint.Lists.Graph;
using JamLabs.SharePoint.Lists.Mapping;
using JamLabs.SharePoint.Lists.Metadata;
using JamLabs.SharePoint.Lists.Migrations;
using JamLabs.SharePoint.Lists.Monitoring;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Permissions;
using JamLabs.SharePoint.Lists.Provisioning;
using JamLabs.SharePoint.Lists.Recommendations;
using JamLabs.SharePoint.Lists.Repositories;
using JamLabs.SharePoint.Lists.Status;
using JamLabs.SharePoint.Lists.Sync;
using JamLabs.SharePoint.Lists.Validation;

namespace JamLabs.SharePoint.Lists.Tests;

public sealed class RepositoryFactoryTests
{
    [Fact]
    public void RepositoryFactory_resolves_typed_list_binding_by_org_and_model()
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
                options.ListId = "default-list";
                options.ClientSecret = "secret-a";
            }, isDefault: true);

            builder.AddTypedList<CustomerRecord>("org-a", "customers-list");
            builder.AddTypedList<AuditRecord>("org-a", "audits-list");
        });

        using var provider = services.BuildServiceProvider();
        var factory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
        var customerRepository = factory.Create<CustomerRecord>("org-a");
        var auditRepository = factory.Create<AuditRecord>("org-a");

        Assert.Equal("customers-list", customerRepository.ListId);
        Assert.Equal("audits-list", auditRepository.ListId);
    }

    [Fact]
    public void RepositoryFactory_allows_explicit_list_override()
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
                options.ListId = "default-list";
                options.ClientSecret = "secret-a";
            }, isDefault: true);

            builder.AddTypedList<CustomerRecord>("org-a", "customers-list");
        });

        using var provider = services.BuildServiceProvider();
        var factory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
        var repository = factory.Create<CustomerRecord>("org-a", "tenant-specific-list");

        Assert.Equal("tenant-specific-list", repository.ListId);
    }

    [Fact]
    public void Default_repository_requires_default_org_registration()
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
            });

            builder.AddOrganization("org-b", options =>
            {
                options.TenantId = "tenant-b";
                options.ClientId = "client-b";
                options.SiteId = "site-b";
                options.ListId = "list-b";
                options.ClientSecret = "secret-b";
            });
        });

        using var provider = services.BuildServiceProvider();

        var exception = Assert.Throws<InvalidOperationException>(
            () => provider.GetRequiredService<SharePointListRepository<CustomerRecord>>());

        Assert.Contains("No default SharePoint organization", exception.Message, StringComparison.OrdinalIgnoreCase);
    }
}
