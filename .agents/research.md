# Research — JamLabs.SharePoint.Lists (onboarding run)

Run: onboard-project (read-only). Repo: TheJamLabs/JamLabs.SharePoint.Lists @ d2c7ce2 (main).
Standard: repo's own `QWEN.md` contract + house standard-process conventions
(secret hygiene, tests, CI/CD, security, documentation, hindsight memory,
GitHub backlog discipline, Continuous Assurance Record).

## 1. Architecture as-built

**.NET 10 class-library framework** (NuGet-packable), two projects:

- `src/JamLabs.SharePoint.Lists.Abstractions` — contracts only: attributes
  (`SharePointAttributes.cs`), coordination, diagnostics, migrations,
  permissions, policies, provisioning, status, sync contract files.
- `src/JamLabs.SharePoint.Lists` — implementation, ~61 files / ~6,589 LOC:
  - **Graph layer** (`Graph/`): `GraphSharePointListClient` over `HttpClient`
    talking to `https://graph.microsoft.com/v1.0` (items CRUD, ETag,
    pagination via `@odata.nextLink`); token providers
    (`GraphAccessTokenProvider` + factory) supporting client secret,
    certificate thumbprint, and managed identity (Azure.Identity 1.21.0).
  - **Repositories** (`Repositories/`): generic
    `SharePointListRepository<T>` + factory + configured repository;
    attribute-driven POCO mapping (`Mapping/SharePointEntityMapper`,
    `SharePointListItemDocument`, `Metadata/SharePointModelMetadataProvider`).
  - **Sync** (`Sync/`): `SharePointSyncEngine` — bidirectional diff of two
    `ISyncEndpoint<T>` sets (add/update/delete/conflict buckets),
    `LastWriterWinsConflictResolver`.
  - **Provisioning/Migrations** (`Provisioning/`, `Migrations/`):
    `SchemaDiffEngine`, `ProvisioningOrchestrator`, `GraphSchemaProvisioningAdapter`,
    `FileMigrationHistoryStore`, `GraphMigrationHistoryStore`,
    `DenyDestructiveMigrationApprovalPolicy`, `MigrationExecutor`, plan registry/resolver.
  - **Coordination** (`Coordination/`): distributed lock providers —
    File, Graph, NoOp.
  - **Diagnostics/Monitoring/Status** (`Diagnostics/`, `Monitoring/`, `Status/`):
    `FrameworkErrorClassifier`, structured-logger emitter, NoOp metrics emitter,
    `ExpirationMonitor` (secret/cert expiry), `InMemoryOperationalStatusStore`.
  - **Validation/Permissions/Recommendations** (`Validation/`, `Permissions/`,
    `Recommendations/`): Entra config validator, options validator,
    `GraphPermissionValidator`, `IndexRecommendationService`.
  - **Composition** (`DependencyInjection.cs`): `AddJamLabsSharePointLists`
    — single-org overload and multi-org builder overload
    (`SharePointConfigurationBuilder` → registry with org-key resolution);
    registers ~35 singletons (all `AddSingleton`, no scoped/transient).

**Data flow:** consumer POCO → attribute metadata → entity mapper →
Graph item document → HttpClient → Microsoft Graph. Sync engine diffs
endpoint sets keyed by a selector; conflict resolution pluggable.

**Lifecycle:** DI-registered at app start; options validated by
`SharePointListOptionsValidator` / `EntraApplicationConfigurationValidator`;
expiry monitored by `ExpirationMonitor`.

## 2. Conventions and patterns

- Namespace-per-folder mirroring; `sealed` classes; interfaces in Abstractions.
- `ConfigureAwait(false)` throughout async code; `ArgumentNullException.ThrowIfNull` guards.
- Nullable enabled, implicit usings, `LangVersion=latest`, XML doc generation on
  (`GenerateDocumentationFile`, NoWarn 1591).
- xUnit tests (`[Fact]`/`[Theory]`), coverlet.collector referenced.
- `.gitattributes` enforces LF (`* text=auto eol=lf`).
- GPL-3.0-or-later licensing (LICENSE + `PackageLicenseExpression`).
- History shows prior agent-driven waves: "SafeCheck-ready framework hardening"
  (PR #1/#2), "wave-2 framework hardening" (PR #6), GPL-3.0 readiness audit (PR #7).

## 3. Test and CI/CD coverage

- **Tests:** ONE file — `tests/JamLabs.SharePoint.Lists.Tests/FrameworkTests.cs`
  (2,248 lines, 51 Fact/Theory) covering framework behaviour incl. lock providers
  (commit f6b2686 "add lock provider test coverage"). No per-subsystem test files,
  no integration tests (Graph calls untested against a fake/stub HTTP layer beyond
  unit seams), no coverage gate in CI.
- **CI:** Azure DevOps only — `.azuredevops/azure-pipelines.yml`:
  trigger/pr on `main`, ubuntu-latest, .NET 10 SDK, restore → build (Release) →
  test → pack runtime package. **No GitHub Actions at all** (no `.github/`),
  so no PR checks on GitHub, no security scanning, no daily assurance pipeline.
- **CAR (Continuous Assurance Record):** `enable.py --check` → NOT enabled.
  Missing `scripts/car/{car-scan.py,verifier.py,car.schema.v0.1.json}` and
  `.github/workflows/assurance-daily.yml`. Per the standard this is a
  standing directive → **Blocking gap**.

## 4. Documentation

- `README.md` (8.2 KB): features, getting-started (single-org + multi-org),
  reasonably good for a framework.
- No `docs/`, no `docs/adr/`, no `GLOSSARY.md` — QWEN.md requires a GLOSSARY.md
  maintained by the Architect and ADRs for non-trivial decisions. **Gaps.**

## 5. STANDARDS GAP AUDIT

| # | Gap | Evidence | Severity | Standard rule |
|---|-----|----------|----------|---------------|
| G1 | No daily assurance (CAR) pipeline; scanners not vendored | `enable.py --check` exit 1: missing scripts/car/* and .github/workflows/assurance-daily.yml | **Blocking** | CAR standing directive |
| G2 | No GitHub-side CI/PR checks; CI exists only in Azure DevOps | no `.github/`; `.azuredevops/azure-pipelines.yml` only | **Blocking** | CI/CD convention (every project carries CI; GitHub repo needs PR checks) |
| G3 | No GLOSSARY.md | `ls GLOSSARY.md` → missing; QWEN.md shared rules require it | should-fix | QWEN.md "Shared engineering rules" |
| G4 | No docs/adr/ ADRs despite many non-trivial decisions (deny-destructive migration policy, LWW sync, file/graph lock providers) | no `docs/` dir | should-fix | QWEN.md ADR rule |
| G5 | Test organisation: 51 tests in one 2,248-line file; no coverage gate | `tests/.../FrameworkTests.cs` | should-fix | Tests convention (verifiable, maintainable) |
| G6 | Stale package metadata: RepositoryUrl/PackageProjectUrl point to `Dostoy1024/...` but repo moved to `TheJamLabs/...` | `Directory.Build.props` lines 8,10 | should-fix | Accuracy of shipped metadata |
| G7 | No secret-scanning / dependency-audit step in any pipeline | azure-pipelines.yml has no scan steps; no GitHub scanning | should-fix (becomes covered by G1/G2 fix) | Security convention |
| G8 | No `.agents/` artifacts before this run; pipeline ledger absent | repo had no `.agents/` | nice-to-have (fixed by this run) | QWEN.md artifact rules |
| G9 | No CODEOWNERS / contributing / issue templates | no `.github/` | nice-to-have | Backlog discipline convention |
| G10 | README lacks architecture/operations sections (sync semantics, lock providers, migrations) | README.md content | nice-to-have | Documentation convention |

Secret hygiene check: no hardcoded real secrets found in src/tests/config
(test fixtures use placeholder `"secret-a"`/`"secret-b"` — acceptable).

## 6. Risks and open questions

- **R1:** Graph client (`AddHttpClient("JamLabs.SharePoint.Lists.Graph")`,
  `DependencyInjection.cs:87`) has NO resilience/retry policy configured — no
  Polly, no `AddStandardResilienceHandler`; transient Graph failures (429/5xx)
  surface raw to callers. Risk-accepted candidate, needs Architect view.
- **R2:** ~~All-singleton DI registrations: `SharePointListRepository<T>` as
  singleton may be fine (stateless) but should be confirmed by Architect.~~
  [Corrected by Reviewer: `SharePointListRepository<T>` is registered
  `AddTransient` (`DependencyInjection.cs:88`); only infrastructure services
  are singletons, and they are stateless. No action needed.]
- **R3:** `InMemoryOperationalStatusStore` / `InMemorySchemaInventoryProvider`
  are non-durable defaults — fine for a library, document it.
- **Q1:** Is Azure DevOps the intended production CI (repo has both ADO yaml and
  GitHub remote)? The GitHub side still needs PR checks + CAR per standard.
  → Ask user only if it materially changes G2; default: keep ADO, add GitHub
  checks + CAR.
- **Q2:** NuGet feed/publishing not in CI (pack only). Out of scope unless user wants it.

## 7. Memory

Hindsight bank `coding-agent::JamLabs.SharePoint.Lists` EXISTS with pages:
Core concepts, Component map, Initiatives and enhancements, Conventions and
patterns, Key decisions and rationale. This research builds on them (no
contradiction found). Reconciliation happens in the Hindsight stage.