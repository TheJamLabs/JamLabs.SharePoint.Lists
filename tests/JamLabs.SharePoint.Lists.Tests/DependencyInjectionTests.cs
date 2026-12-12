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

public sealed class DependencyInjectionTests
{
    [Fact]
    public void DependencyInjection_supports_default_and_org_keyed_repositories()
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
            }, isDefault: true);
        });

        using var provider = services.BuildServiceProvider();
        var defaultRepository = provider.GetRequiredService<SharePointListRepository<CustomerRecord>>();
        var factory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
        var orgARepository = factory.Create<CustomerRecord>("org-a");

        Assert.Equal("org-b", defaultRepository.OrganizationKey);
        Assert.Equal("org-a", orgARepository.OrganizationKey);
    }
}
