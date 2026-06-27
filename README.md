# JamLabs.SharePoint.Lists

Graph-backed building blocks for SharePoint Online list applications on .NET 10.

## Features

- Attribute-driven POCO mapping for SharePoint list models
- App-only authentication for single-site SharePoint Online access
- Single-org and multi-org configuration models with runtime org-key resolution
- Graph-based list item read, write, and delete operations
- Bidirectional sync orchestration with diff reporting and pluggable conflict resolution
- Entra configuration checks plus secret/certificate expiry monitoring
- Advisory index recommendations based on model metadata and query observations

## Getting started

```csharp
using JamLabs.SharePoint.Lists;
using JamLabs.SharePoint.Lists.Attributes;
using JamLabs.SharePoint.Lists.Options;
using JamLabs.SharePoint.Lists.Repositories;
using Microsoft.Extensions.DependencyInjection;

var services = new ServiceCollection();

services.AddJamLabsSharePointLists(options =>
{
    options.TenantId = "<tenant-id>";
    options.ClientId = "<client-id>";
    options.SiteId = "<site-id>";
    options.ListId = "<list-id>";
    options.ClientSecret = "<client-secret>";
    options.ClientSecretExpiresOn = DateTimeOffset.UtcNow.AddMonths(6);
});

var provider = services.BuildServiceProvider();
var repository = provider.GetRequiredService<SharePointListRepository<CustomerListItem>>();
```

For admin tools that manage many customer/org configurations at once:

```csharp
using JamLabs.SharePoint.Lists.Repositories;

services.AddJamLabsSharePointLists(builder =>
{
    builder.AddOrganization("org-a", options =>
    {
        options.TenantId = "<tenant-a>";
        options.ClientId = "<client-a>";
        options.SiteId = "<site-a>";
        options.ListId = "<list-a>";
        options.ClientSecret = "<secret-a>";
    });

    builder.AddOrganization("org-b", options =>
    {
        options.TenantId = "<tenant-b>";
        options.ClientId = "<client-b>";
        options.SiteId = "<site-b>";
        options.ListId = "<list-b>";
        options.ClientSecret = "<secret-b>";
    }, isDefault: true);
});

var provider = services.BuildServiceProvider();
var repositoryFactory = provider.GetRequiredService<ISharePointListRepositoryFactory>();
var orgARepository = repositoryFactory.Create<CustomerListItem>("org-a");
```

```csharp
[SharePointList("Customers")]
public sealed class CustomerListItem
{
    [SharePointItemId]
    public string? ItemId { get; set; }

    [SharePointETag]
    public string? ETag { get; set; }

    [SharePointModified]
    public DateTimeOffset? Modified { get; set; }

    [SharePointField("ExternalId", IsKey = true, IsIndexed = true, IsFilterable = true)]
    public string ExternalId { get; set; } = string.Empty;

    [SharePointField("Title", IsSortable = true)]
    public string Name { get; set; } = string.Empty;
}
```

## Sync orchestration

`SharePointSyncEngine` works against `ISyncEndpoint<T>` so you can sync SharePoint list models with other persistence layers. The default pattern is:

1. Provide a key selector and, for last-writer-wins, a modified timestamp selector.
2. Use the built-in `LastWriterWinsConflictResolver<T>` or pass a custom resolver.
3. Review the returned `SyncReport<T>` to inspect adds, updates, deletes, and conflicts.

Delete propagation is opt-in through `SyncOptions<T>` because list mirroring and true tombstone handling are different operational choices.

## Operational guidance

- `EntraApplicationConfigurationValidator` surfaces configuration and expiry issues early, per org or across all orgs.
- `ExpirationMonitor` produces warnings before secrets or certificates expire, per org or across all orgs.
- `IndexRecommendationService` highlights non-indexed fields that are hot in filter/sort workloads.

## Build

```powershell
dotnet restore
dotnet build JamLabs.SharePoint.Lists.sln
dotnet test JamLabs.SharePoint.Lists.sln
```
