# Architecture — standards gap-closure design (onboarding run)

Input: `.agents/research.md` (gaps G1–G10). Objective per `.agents/pipeline.md`:
close the standards gaps with minimal complexity, no production-code redesign.
This is an **operational/standards architecture**, not a feature redesign —
the as-built framework architecture stays intact.

## Design principles

1. **Minimal diff, no framework redesign.** Gaps are process/CI/docs gaps;
   the fix must not touch `src/` behaviour except where a gap demands it
   (none do, except optional test reorganisation which is test-only).
2. **Operational simplicity.** Prefer the bundled CAR kit and one GitHub
   Actions workflow over bespoke tooling.
3. **Keep Azure DevOps.** It is the existing production CI (Q1 default);
   GitHub gets PR checks + CAR, ADO keeps build/test/pack. No migration.
4. **Backlog-first.** This run files issues; the design below is what each
   issue must deliver.

## Target state per gap area

### A1. Continuous Assurance Record (G1 — Blocking)

- Vendor the kit: `scripts/car/{car-scan.py, verifier.py, car.schema.v0.1.json}`
  (from the assurance skill's `car/` dir) and install
  `.github/workflows/assurance-daily.yml` from `templates/github-actions-daily.yml`
  via `enable.py --repo . --apply`.
- The daily workflow installs scanners on the runner, runs `car-scan.py`,
  writes `.agents/car/` records, verifies with `verifier.py`, commits back.
- Findings never fail the build; an inadmissible CAR does.
- **Alternative considered:** ADO-only CAR via `azure-pipelines-daily.yml`
  template. Rejected as sole mechanism because the repo's primary remote is
  GitHub and the standard's check tooling targets the GitHub workflow; the ADO
  template remains a documented option if the team later moves CI wholly to ADO.

### A2. GitHub CI + PR checks (G2 — Blocking)

- Add `.github/workflows/ci.yml`: on PR + push to `main` — setup .NET 10,
  restore, build (Release), test, pack. Mirrors `.azuredevops/azure-pipelines.yml`
  so both platforms agree.
- This gives GitHub-side PR status checks (required by the standard's CI/CD
  convention and makes PR review evidence visible on GitHub).
- **Dependency:** none; independent of A1 but shares the `.github/` directory.

### A3. Security scanning in pipelines (G7 — should-fix)

- Covered by A1 (CAR runs Trivy/Grype-class scanners daily) and A2 (add a
  `dotnet` dependency-audit step — e.g. `dotnet list package --vulnerable`
  with `--include-transitive` — to both CI pipelines; fail on known-vulnerable
  packages).
- GitHub's native secret scanning + dependency graph: enable via repo settings
  (documented as a settings task, not code).

### A4. Knowledge artifacts (G3, G4 — should-fix)

- **GLOSSARY.md** at repo root: domain vocabulary (SharePoint list model,
  org key, sync endpoint, conflict resolution, migration plan, schema diff,
  distributed lock, CAR). Architect owns it per QWEN.md; drafted in this run.
- **docs/adr/**: ADRs for the existing non-trivial decisions that are already
  made and should be recorded, not re-litigated:
  - ADR-0001: Deny-destructive migration approval policy as default.
  - ADR-0002: Last-writer-wins as default conflict resolver.
  - ADR-0003: File/Graph/NoOp distributed lock provider trio.
  - ADR-0004: GPL-3.0-or-later licensing.
  - ADR-0005: CAR daily assurance pipeline (this run's decision).
  - ADR-0006: Dual CI (ADO build/test/pack + GitHub PR checks/CAR).

### A5. Test organisation (G5 — should-fix)

- Split `FrameworkTests.cs` (2,248 lines, 51 tests) into per-subsystem files
  mirroring `src/` folders (Mapping, Sync, Coordination, Migrations,
  Provisioning, Validation, Diagnostics, Repositories, Options).
  Test-only change; no production code touched.
- Add coverage collection (coverlet already referenced) and a coverage gate
  step in CI (threshold set by the implementation run, e.g. fail under 70%
  on the implementation project) — or record a risk-accepted decision if the
  team prefers no hard gate.
- **Trade-off:** splitting is mechanical but touches many lines; kept as one
  backlog item with a checklist, not many.

### A6. Package metadata accuracy (G6 — should-fix)

- Fix `Directory.Build.props`: `RepositoryUrl` and `PackageProjectUrl` →
  `https://github.com/TheJamLabs/JamLabs.SharePoint.Lists`.
- One-line change; verify `dotnet pack` metadata afterwards.

### A7. Repository hygiene (G9, G10 — nice-to-have)

- `.github/`: CODEOWNERS, issue templates (bug/feature), PULL_REQUEST_TEMPLATE.
- README: add Architecture, Sync semantics, Lock providers, Migrations,
  Operations (CAR) sections; link docs/adr.

## Risks and trade-offs

- **R1 (from research): Graph client has no resilience policy.** Out of scope
  for onboarding (it is a framework behaviour change, not a standards gap).
  Recommend a follow-up feature run; record as risk-accepted debt here.
- **R2: all-singleton DI.** Confirmed acceptable for a stateless library;
  document in README rather than change. Risk-accepted.
- **R3: in-memory defaults non-durable.** Document as "defaults for
  single-node use; swap via DI". Risk-accepted.
- Dual-CI drift risk: two pipelines must stay in sync. Mitigation: keep both
  minimal and identical in steps; ADR-0006 records the decision.

## Dependencies between work areas

- A1 and A2 both create `.github/` — do A2 first (smaller), then A1 (kit install).
- A4 (glossary/ADRs) is independent; ADR-0005/0006 depend on A1/A2 decisions
  being made (they are, by this design).
- A5 depends on nothing; schedule after A2 so the coverage gate runs in CI.
- A6 independent, trivial.
- A7 last (documents what A1–A6 established).

## Effort estimates (work areas)

| Area | Effort |
|---|---|
| A2 GitHub CI | S |
| A1 CAR install | S |
| A3 scanning steps + settings | S |
| A4 glossary + ADRs | M |
| A5 test split + coverage gate | M |
| A6 metadata fix | XS |
| A7 hygiene + README | S |

## Alternatives considered (summary)

- Migrate CI wholly to GitHub Actions and drop ADO — rejected (ADO is existing
  production CI; migration is out of onboarding scope).
- Hard coverage gate vs advisory — left to implementation run; design allows both.
- CAR on ADO only — rejected (see A1).
---

# Architecture — helpdesk-integration design (R1–R7)

Run: feature-project. Input: `.agents/research.md` (helpdesk section). Design principle:
additive, opt-in public surface; safe defaults unchanged; every new behaviour testable
without network.

## A1. No-delete reconciliation (R1)

- New enum member `ProvisioningExecutionMode.ReconcileNoDelete` (append at end — enum
  member order is not part of the persisted contract; details strings use names).
  Semantics: like `ApplyAllAllowed` but `DeleteColumn` operations are **skipped with a
  warning**, never executed. The plan still shows the DeleteColumn operation (drift
  visibility); only execution is suppressed.
- `ProvisioningOrchestrator.ReconcileAsync`: add a branch before execution —
  `mode == ReconcileNoDelete && operation.OperationType == DeleteColumn` →
  status `Skipped`, warning "Skipped: no-delete reconciliation mode suppresses column
  deletion." Mirrors the existing ApplyNonBreaking skip shape.
- Also wire the dead `IProvisioningConflictPolicy`? **No** — out of scope; leaving it
  dead is recorded as risk-accepted debt (it predates this run; reviving it would change
  Conflict semantics without a requirement).
- ADR-0009 records the decision (no-delete mode + why deletes stay visible in the plan).

## A2. Choices on ExistingColumnSchema + drift (R2)

- `ExistingColumnSchema` gains `IReadOnlyList<string>? Choices = null` appended as the
  last positional parameter (source-compatible: all 17 construction sites use named or
  earlier positional args).
- `GraphSchemaProvisioningAdapter.GetColumnsAsync`: read `choice.choices` (array of
  strings) into `Choices` for Choice columns; null otherwise.
- `SchemaDiffEngine`: when both declared and current columns are `Choice` and both have
  non-null Choices, compare as ordered sets:
  - drift detected → `UpdateColumn` (non-breaking) with details
    `choices.from` / `choices.to` (unit-separator joined, same encoding as create path)
    and `columnType` for the executor payload.
  - Rationale: Graph PATCH of `choice.choices` is allowed and does not delete item data;
    SharePoint keeps existing values, so this is non-breaking. Removal of a choice that
    items still use is surfaced in the details for operator review, not blocked.
  - Null Choices on either side = "not declared/unknown" → no comparison (backward
    compatible with hand-built inventories).
- `GraphSchemaProvisioningAdapter.BuildUpdateColumnPayload`: emit
  `choice = { choices = [...] }` when details carry `choices.to` and columnType is Choice.
- `BuildCreateColumnPayload` already sends choices on create — unchanged.

## A3. Point-read with ETag (R3)

- `IGraphListClient` gains `Task<SharePointListItemDocument> GetItemAsync(string itemId,
  CancellationToken cancellationToken)` (additive; sole implementor in-repo; pre-1.0).
- `GraphSharePointListClient.GetItemAsync`: GET `items/{id}?$expand=fields`, 404 →
  `InvalidOperationException` ("item not found"), returns document with ItemId + ETag.
- `ConfiguredSharePointListRepository<T>` gains `GetItemAsync(string itemId, ...)` and
  `SharePointListRepository<T>` (ISyncEndpoint wrapper) gains the same passthrough —
  returns `T` with `[SharePointItemId]`/`[SharePointETag]`/`[SharePointModified]` populated,
  ready for an If-Match save via `UpsertAsync`. Diagnostics + logging mirrored from
  GetAllAsync (operation `repository.get-item`).
- Optimistic concurrency flow becomes: GetItemAsync → mutate POCO → UpsertAsync (ETag
  round-trips through the mapper; 412 → InvalidOperationException already implemented).

## A4. Selective field update (R4)

- Caller-supplied changed-field set (no magic dirty tracking):
  - `SharePointEntityMapper.ToDocument<T>(T entity, IReadOnlyCollection<string>? changedFieldNames)`
    overload: when the set is provided, only properties whose `FieldName` is in the set
    (ordinal-ignore-case) are written; ItemId/ETag/Modified special properties still map.
    Unknown names in the set are ignored (defensive) — no throw, but a debug log is not
    possible (mapper has no logger); documented instead.
  - `IGraphListClient.UpsertAsync` already PATCHes exactly `document.Fields` — no change.
  - `ConfiguredSharePointListRepository<T>.UpsertAsync` gains an overload
    `UpsertAsync(T item, IReadOnlyCollection<string> changedFieldNames, CancellationToken)`
    and `SharePointListRepository<T>` passthrough. The parameterless-field overload keeps
    full-document semantics (backward compatible).
- Empty changed set → throws ArgumentException (nothing to write is a caller bug).
- ADR-0009 records: explicit changed-field API chosen over reflection-based dirty
  tracking (POCOs are detached; no change tracker exists; inference from defaults is unsafe).

## A5. PEM certificate support (R5)

- `SharePointListOptions` gains (appended): `string? CertificatePath`, `string? CertificateBase64`,
  `string? CertificatePassword`.
- `GraphAccessTokenProvider.CreateCredential` order becomes: managed identity → client
  secret → **PEM (CertificateBase64 preferred, else CertificatePath)** → store thumbprint.
  PEM parsed via `X509Certificate2.CreateFromPem` (base64 decoded first) or
  `X509Certificate2.CreateFromPemFile`; password forwarded when present. Clear errors:
  both set → InvalidOperationException; neither → fall through to thumbprint (existing
  behaviour, including the "not found in store" error).
- `SharePointListOptionsValidator`: certificate mode = thumbprint OR CertificatePath OR
  CertificateBase64 (any one). PEM+thumbprint together = still one certificate mode (same
  credential), but PEM-with-secret or PEM-with-MI = multi-source failure (count 2).
  Validation of PEM parseability is NOT done in the validator (IO at validate time is a
  side effect); parse errors surface at first token acquisition.
- `ExpirationMonitor`: when CertificatePath/Base64 set, parse the cert and add expiry
  alerts (same warning/error codes); parse failure → Error alert
  `certificate-pem-unreadable` (monitor must not crash — same pattern as store errors).
- `GraphListClientFactory.CreateOptionsSnapshot`: copy the three new fields (the bug magnet).
- ADR-0009 records PEM precedence and why base64 wins over path (Key Vault export path).

## A6. Query options on GetItemsAsync (R6)

- New record `GraphItemQueryOptions(int? Top, IReadOnlyList<string>? Select,
  string? OrderBy, string? Filter)` in `JamLabs.SharePoint.Lists.Graph` (implementation
  project — it is a Graph transport concern, not a contract; `IGraphListClient` lives in
  the implementation project too, so no Abstractions delta).
- `IGraphListClient` gains overload
  `GetItemsAsync(GraphItemQueryOptions query, CancellationToken cancellationToken)`;
  existing method delegates with null options (source-compatible).
- `GraphSharePointListClient`: build query string —
  `$expand=fields` always; `$top=N`; `$select=fields/A,fields/B` (prefix each select name
  with `fields/` unless already prefixed); `$orderby=<raw>`; `$filter=<raw>`. Values are
  passed through as given (caller owns OData syntax); names are URL-encoded. Pagination
  loop unchanged ($top is per-page in Graph; nextLink still followed).
- `ConfiguredSharePointListRepository<T>.GetAllAsync` gains overload with
  `GraphItemQueryOptions` (documents mapped as usual); `SharePointListRepository<T>`
  passthrough. ISyncEndpoint unchanged (sync needs full documents).

## A7. Credential seam / external tokens (R7)

- `SharePointListOptions` gains `bool TokensSuppliedExternally` (default false).
- `SharePointListOptionsValidator`: when true — TenantId/ClientId checks waived,
  credentialModeCount check waived, SiteId/ListId/BaseUrl/Scope/ExpirationWarningDays
  still enforced. When false — behaviour identical to today.
- `GraphAccessTokenProviderFactory` seam: new interface
  `IGraphAccessTokenProviderFactory` stays; add optional registration
  `UseExternalGraphAccessTokenProvider(Func<string, IGraphAccessTokenProvider>)` in
  DependencyInjection (Replace pattern, like UseGraphMigrationHistoryStore). When the
  bridge registers it, no credential options are needed at all.
- Documented mode: "tokens supplied externally" = set `TokensSuppliedExternally = true`
  AND register the provider replacement. The flag alone passes validation but the default
  provider would still fail at token time with a clear message (add that message: when
  TokensSuppliedExternally and no credential configured, throw InvalidOperationException
  naming the UseExternalGraphAccessTokenProvider extension).
- ADR-0009 records the seam and the fail-closed default.

## Data-model deltas summary

| Type | Delta | Compatibility |
|---|---|---|
| `ProvisioningExecutionMode` | + `ReconcileNoDelete` | additive enum member |
| `ExistingColumnSchema` | + `Choices` (last, optional) | source-compatible |
| `SharePointListOptions` | + `CertificatePath`, `CertificateBase64`, `CertificatePassword`, `TokensSuppliedExternally` | additive props |
| `IGraphListClient` | + `GetItemAsync`, + `GetItemsAsync(GraphItemQueryOptions, ct)` | additive members (pre-1.0) |
| `SharePointEntityMapper` | + `ToDocument` overload | additive |
| Repositories | + `GetItemAsync`, + selective `UpsertAsync` overload, + `GetAllAsync(options)` overload | additive |
| `GraphItemQueryOptions` | new record | new type |
| `DependencyInjection` | + `UseExternalGraphAccessTokenProvider` | additive |

## Alternatives considered

- R1: revive `IProvisioningConflictPolicy` as the suppression hook — rejected: the
  interface is about Conflict overrides, not delete suppression; overloading it muddies
  both. A dedicated enum mode is explicit and discoverable.
- R2: classify choice drift as Conflict (breaking) — rejected: Graph allows PATCHing
  choices without data loss; blocking would make schema sync unusable for helpdesk
  choice maintenance. Surfaced in details instead.
- R4: reflection dirty-tracking / snapshot-diff — rejected: detached POCOs, no tracker;
  an explicit changed-field set is honest and testable.
- R5: require thumbprint even for PEM — rejected: Flex Consumption/Key Vault export path
  has no store; PEM is the native format there.
- R7: auto-detect external tokens — rejected: magic; an explicit flag + DI replacement is
  fail-closed and greppable.

## Risks

- Additive `IGraphListClient` members break out-of-tree implementors (none known;
  pre-1.0; documented in ADR-0009 + release notes).
- `ReconcileNoDelete` enum append: consumers switching exhaustively on the enum will get
  a compile warning — acceptable, documented.
- PEM options increase the credential surface; validator keeps exactly-one semantics and
  the monitor never crashes on unreadable PEM (alert instead).
