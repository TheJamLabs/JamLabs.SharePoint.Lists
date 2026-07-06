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

For multi-list systems under one org, register typed list bindings once and resolve by `(organizationKey, modelType)`:

```csharp
services.AddJamLabsSharePointLists(builder =>
{
    builder.AddOrganization("org-a", options =>
    {
        options.TenantId = "<tenant-a>";
        options.ClientId = "<client-a>";
        options.SiteId = "<site-a>";
        options.ListId = "<fallback-default-list>";
        options.ClientSecret = "<secret-a>";
    }, isDefault: true);

    builder.AddTypedList<CustomerListItem>("org-a", "<customers-list-id>");
    builder.AddTypedList<AuditListItem>("org-a", "<audits-list-id>");
});

var customers = repositoryFactory.Create<CustomerListItem>("org-a"); // uses typed binding
var audits = repositoryFactory.Create<AuditListItem>("org-a"); // uses typed binding
```

For advanced tenancy routing, override list ID per call:

```csharp
var tenantScopedRepo = repositoryFactory.Create<CustomerListItem>("org-a", "<override-list-id>");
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
- `IDiagnosticsEmitter` emits structured operation diagnostics (operation, org, site/list, model, duration, result).
- `IMetricsEmitter` provides hooks for Graph request latency/failures, provisioning drift counts, and migration outcomes.

## Permissions orchestration

- `IPermissionValidator` supports both read-only validation and apply-and-validate modes.
- `IAggregatePermissionValidator` validates all typed list bindings (or explicit list targets) in one call and returns per-list outcomes.
- In `ApplyAndValidate`, the default Graph validator attempts app principal assignment for missing site/list scopes, then revalidates final state.
- Outcomes are explicit (`Granted`, `Missing`, `Partial`, `Conflict`) and include assignment status.

## Startup coordination and status reporting

- `IDistributedLockProvider` coordinates reconcile/migration startup work across instances.
- Default lock provider is `FileDistributedLockProvider`; switch to Graph-backed locking with `UseGraphDistributedLockProvider()`.
- `IOperationalStatusReporter` exposes per-org/list operational summaries (last reconcile, drift count, permission outcome, migration version/result).

## Versioning and compatibility policy

- The package follows semantic versioning (SemVer).
- `MAJOR` releases may include breaking API/behavior changes and require migration review.
- `MINOR` releases add backward-compatible features and extension points.
- `PATCH` releases are backward-compatible fixes only.
- Public interfaces in `JamLabs.SharePoint.Lists.Abstractions` are the stability boundary for integrators.
- Destructive schema operations remain opt-in through explicit migration approval policies; defaults remain non-destructive.

## Framework readiness test matrix

- **Unit coverage:** metadata-to-schema mapping, schema diff generation, migration ordering/planning, index drift detection, credential mode validation.
- **Graph operation coverage:** list item pagination, create/update/delete request flows, permission validation probes and assignment flow behavior.
- **Regression coverage:** multi-org routing, typed multi-list routing by `(organizationKey, modelType)`, explicit list override routing, credential parity across secret/certificate/managed identity.

## SafeCheck completion mapping

The framework is ready for SafeCheck bridge removal when consumer integration passes with these framework capabilities enabled:

- Declarative schema + index metadata reconciled via `IProvisioningOrchestrator` (`ValidateOnly` in production, `ApplyNonBreaking` in controlled environments).
- Typed repository registrations for all SafeCheck aggregates using `AddTypedList<TModel>` (no one-org-per-list workaround required).
- Permission validation and apply-and-validate orchestration available through `IPermissionValidator`.
- Migration execution/history + destructive approval policy available through `IMigrationExecutor` and `IMigrationApprovalPolicy`.
- Distributed startup coordination and operational status reporting available through `IDistributedLockProvider` and `IOperationalStatusReporter`.
- No SafeCheck-specific Graph schema management or provisioning bridge required in runtime startup path.

## Build

```powershell
dotnet restore
dotnet build JamLabs.SharePoint.Lists.sln
dotnet test JamLabs.SharePoint.Lists.sln
```

## License

This project is licensed under the GNU General Public License v3.0 or later
(`GPL-3.0-or-later`). See `LICENSE` for the full text.
