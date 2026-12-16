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
- Helpdesk integration (ADR-0009): no-delete schema reconciliation, choice-drift detection,
  point reads with ETag optimistic concurrency, selective field updates, PEM certificate
  credentials, OData query options on item listing, and an external-token credential seam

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

## Helpdesk integration (ADR-0009)

The framework supports helpdesk-style ticket/message workloads through seven capabilities (ADR-0009):

**No-delete reconciliation.** Schema reconciliation can run in `ProvisioningExecutionMode.ReconcileNoDelete`: every allowed operation is applied except `DeleteColumn`, which is reported as Skipped while the drift stays visible in the plan. This serves the helpdesk no-delete rule without weakening the diff engine.

**Choice-drift detection.** `ExistingColumnSchema` now carries the live column's choices (`choiceChoices`), and `SchemaDiffEngine` reports choice drift as a non-breaking `UpdateColumn` with `choices.from`/`choices.to`/`choices.added`/`choices.removed` details.

**Point reads with optimistic concurrency.** `IGraphListClient.GetItemAsync(itemId)` returns a single item with its ETag. Saving the item back sends `If-Match`, so a concurrent modification is rejected (412) instead of clobbered.

**Selective field updates.** `SharePointEntityMapper.ToDocument(record, changedFields)` writes only the columns the caller changed, so untouched columns are never overwritten.

**PEM certificate credentials.** `CertificatePath` / `CertificateBase64` (base64 preferred, mutually exclusive) with optional `CertificatePassword` replace X509Store thumbprints for Flex Consumption SKU and Key Vault export paths. Expiry monitoring covers PEM certificates too.

**Query options on listing.** `GetItemsAsync(GraphItemQueryOptions)` applies `$top`, `$select`, `$orderby` and `$filter` for paging and projection in ticket/message listings.

**External-token credential seam.** Set `TokensSuppliedExternally = true` and register `services.UseExternalGraphAccessTokenProvider(factory)` to bridge tokens supplied by the host application (W-041 pattern). The validator waives the credential-source requirement but still requires resource fields (`SiteId`, `ListId`).

```csharp
// External-token mode (host supplies tokens, e.g. via a managed identity bridge)
services.AddJamLabsSharePointLists(builder =>
{
    builder.AddOrganization("org-a", options =>
    {
        options.SiteId = "<site-id>";
        options.ListId = "<list-id>";
        options.TokensSuppliedExternally = true;
    }, isDefault: true);
});

services.UseExternalGraphAccessTokenProvider(orgKey => new MyTokenProvider(orgKey));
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

## Architecture

The framework is a .NET 10 class library in two projects:
`JamLabs.SharePoint.Lists.Abstractions` (contracts — the stability boundary)
and `JamLabs.SharePoint.Lists` (implementation). Data flow: consumer POCO →
attribute metadata → entity mapper → Graph item document → `HttpClient` →
Microsoft Graph. Everything is registered via
`AddJamLabsSharePointLists` (single-org overload or multi-org builder with
org-key resolution); all registrations are singletons, which is acceptable
for this stateless library.

Key subsystems and their folders in `src/JamLabs.SharePoint.Lists/`:

| Subsystem | Folder | Role |
|---|---|---|
| Graph client | `Graph/` | `GraphSharePointListClient` over Graph v1.0 (CRUD, ETag, `@odata.nextLink` pagination); token providers (secret, certificate, managed identity); resilience handler on the Graph HttpClient (ADR-0007) |
| Repositories | `Repositories/` | generic `SharePointListRepository<T>` + factory, typed list bindings by `(org key, model)` |
| Mapping / metadata | `Mapping/`, `Metadata/` | attribute-driven POCO ↔ item-document mapping |
| Sync | `Sync/` | bidirectional diff engine + conflict resolution |
| Provisioning / migrations | `Provisioning/`, `Migrations/` | schema diff, orchestrator, migration executor + history stores |
| Coordination | `Coordination/` | distributed lock providers |
| Diagnostics / monitoring / status | `Diagnostics/`, `Monitoring/`, `Status/` | error classification, expiry monitoring, operational status |
| Validation / permissions | `Validation/`, `Permissions/` | Entra + options validators, permission validation/apply |

Non-trivial design decisions are recorded as one-page ADRs in
[`docs/adr/`](docs/adr/); domain vocabulary is defined in
[`GLOSSARY.md`](GLOSSARY.md).

## Sync semantics

`SharePointSyncEngine` diffs two `ISyncEndpoint<T>` sets (see [Sync
orchestration](#sync-orchestration) above) into add/update/delete/conflict
buckets. When both sides changed the same item, the default resolver is
last-writer-wins by modified timestamp — recorded in
[ADR-0002](docs/adr/ADR-0002-last-writer-wins-conflict-resolver.md); supply
your own `IConflictResolver` via DI for merge or manual-review semantics.
Delete propagation is opt-in through `SyncOptions<T>`.

## Lock providers

Schema provisioning and migrations are coordinated with
`IDistributedLockProvider` so concurrent instances do not race. Three
providers ship — File (single host), Graph (SharePoint-list-backed lease,
multi-host) and NoOp (explicit opt-out) — recorded in
[ADR-0003](docs/adr/ADR-0003-lock-provider-trio.md). Default is
`FileDistributedLockProvider`; switch with `UseGraphDistributedLockProvider()`.

## Migrations

Migration plans are registered versioned step chains
(`MigrationPlanRegistry`/`MigrationPlanResolver`) executed by
`MigrationExecutor`, with history in file or Graph stores. The default
approval policy is deny-destructive: destructive schema-diff entries are
blocked unless explicitly approved — recorded in
[ADR-0001](docs/adr/ADR-0001-deny-destructive-migration-policy.md).

## Operations (CI and assurance)

- **Graph resilience** ([ADR-0007](docs/adr/ADR-0007-graph-resilience.md)):
  the named Graph HttpClient carries a standard resilience handler — retry on
  transient Graph failures (429 throttling with `Retry-After` honoured, 5xx,
  socket faults) with exponential backoff + jitter (3 retries, 1 s base
  delay), a circuit breaker (30% failure ratio), and 10 s per-attempt / 30 s
  total timeouts. Defaults live in `GraphResilienceDefaults` and can be
  overridden via `AddStandardGraphResilienceHandler(options => ...)`.
- **Dual CI** ([ADR-0006](docs/adr/ADR-0006-dual-ci.md)): Azure DevOps
  (`.azuredevops/azure-pipelines.yml`) and GitHub Actions
  (`.github/workflows/ci.yml`) run identical steps — restore, build Release,
  test, vulnerable-package audit, pack. The two files carry keep-in-sync
  headers; change both in the same PR.
- **Coverage** is collected with coverlet and reported as an ADVISORY number
  in CI — there is no hard coverage gate by default.
- **Continuous Assurance Record (CAR)**
  ([ADR-0005](docs/adr/ADR-0005-car-daily-assurance.md)):
  `.github/workflows/assurance-daily.yml` runs scanners daily (04:04 UTC),
  writes a dated record under `.agents/car/`, verifies it independently and
  uploads it as a workflow run artifact (`car-record-<run_id>-attempt-<run_number>`,
  30-day retention). The record is not committed to main (ADR-0005
  Amendment 1). Findings never fail the job; an inadmissible CAR does.
- **Publishing** ([ADR-0008](docs/adr/ADR-0008-nuget-publishing-pipeline.md)):
  `.github/workflows/publish.yml` is prepared but **not activated** — it is
  inert until a maintainer sets the repository variable
  `NUGET_PUBLISH_ENABLED=true`, creates the `nuget-publish` environment, and
  registers NuGet trusted publishing (OIDC) on nuget.org. Once enabled,
  pushing a `v*` tag publishes the package (the tag is the version source;
  untagged packs are `0.1.0-dev`). The activation checklist lives in the
  ADR.

## Contributing

- Follow [`QWEN.md`](QWEN.md) (the repository pipeline contract) and use the
  terms in [`GLOSSARY.md`](GLOSSARY.md) in names and prose.
- **ADR amendment rule:** if your change alters a recorded decision, amend
  the ADR in [`docs/adr/`](docs/adr/) first (or add a superseding ADR) —
  never silently deviate from a recorded decision.
- Keep both CI pipelines in sync (see [Operations](#operations-ci-and-assurance)).
- Releases are tag-driven (`v*`); the NuGet publish workflow is gated and
  inert until activated — see [ADR-0008](docs/adr/ADR-0008-nuget-publishing-pipeline.md)
  before changing anything about publishing.

## License

This project is licensed under the GNU General Public License v3.0 or later
(`GPL-3.0-or-later`). See `LICENSE` for the full text.
