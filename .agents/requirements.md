# Requirements — standards gap-closure plan (onboarding run)

Inputs: `.agents/research.md` (G1–G10), `.agents/architecture.md` (A1–A7),
`.agents/review.md` (corrections applied). Milestone: **Standards gap closure**.
Backlog target: GitHub `TheJamLabs/JamLabs.SharePoint.Lists` (origin remote).

Reviewer corrections baked in: coverage gate is ADVISORY by default (T5.2);
G7 rescoped to incremental scanning only (T3.x); required-status-checks is a
settings task (T3.3); ADR amendment rule stated (T4.3); CI sync comment
headers (T2.3/T3.4); CAR commit-back permissions verified (T1.3).

## Epic E1 — Standards gap closure

As a maintainer, I want the repository to meet the house standard's
CI/CD, security, documentation and backlog conventions, so that future
pipeline runs have verifiable evidence and a governed backlog.

### User story US1 — Daily assurance (CAR) runs on the repository
*Closes G1 (Blocking).*
Acceptance criteria:
- [ ] `scripts/car/{car-scan.py, verifier.py, car.schema.v0.1.json}` vendored
      (installed via `enable.py --repo . --apply`, kit from the assurance skill).
- [ ] `.github/workflows/assurance-daily.yml` present, scheduled daily, runs
      scanners, writes `.agents/car/` record, verifies with `verifier.py`,
      commits back.
- [ ] Workflow has `permissions: contents: write` (or equivalent) verified —
      not assumed (review item 7).
- [ ] A first CAR record exists under `.agents/car/` after the first run, or
      the deferral is recorded.

### User story US2 — GitHub CI gives PR status checks
*Closes G2 (Blocking), G7 (incremental part).*
Acceptance criteria:
- [ ] `.github/workflows/ci.yml` runs on PR + push to `main`: setup .NET 10,
      restore, build Release, test, pack — step list mirrors
      `.azuredevops/azure-pipelines.yml`.
- [ ] `dotnet list package --vulnerable --include-transitive` step added to
      BOTH pipelines (GitHub ci.yml and ADO azure-pipelines.yml).
- [ ] Both pipeline files carry a cross-reference comment header
      ("keep in sync with …") (review item 6).
- [ ] GitHub repo settings: secret scanning + dependency graph enabled;
      `ci` + CAR checks listed as required status checks on `main`
      (settings task, recorded in the issue).

### User story US3 — Knowledge artifacts exist and are current
*Closes G3, G4.*
Acceptance criteria:
- [ ] `GLOSSARY.md` at repo root with domain vocabulary (list model, org key,
      sync endpoint, conflict resolution, migration plan, schema diff,
      distributed lock, CAR).
- [ ] `docs/adr/` contains ADR-0001…0006 per architecture.md §A4.
- [ ] ADRs state that the implementation run must amend an ADR rather than
      silently deviate (review item 5).

### User story US4 — Tests are maintainable and coverage is visible
*Closes G5.*
Acceptance criteria:
- [ ] `FrameworkTests.cs` split into per-subsystem test files mirroring `src/`
      folders; all 51 tests still pass; no test lost.
- [ ] Coverage collection (coverlet) wired into CI with an ADVISORY report
      (no hard gate by default — review item 3); any hard gate is a separate
      maintainer decision.

### User story US5 — Shipped metadata is accurate
*Closes G6.*
Acceptance criteria:
- [ ] `Directory.Build.props` RepositoryUrl/PackageProjectUrl →
      `https://github.com/TheJamLabs/JamLabs.SharePoint.Lists`.
- [ ] `dotnet pack` output metadata verified.

### User story US6 — Repository hygiene and docs
*Closes G9, G10.*
Acceptance criteria:
- [ ] `.github/CODEOWNERS`, issue templates (bug, feature),
      `PULL_REQUEST_TEMPLATE.md`.
- [ ] README gains Architecture, Sync semantics, Lock providers, Migrations,
      Operations (CAR) sections; links docs/adr and GLOSSARY.

## Exhaustive work list (the coder's contract — ordered by dependency)

| ID | Work item | Story | Closes |
|----|-----------|-------|--------|
| T1.1 | Vendor CAR kit: run `enable.py --repo . --apply` (scripts/car/* + assurance-daily.yml) | US1 | G1 |
| T1.2 | Verify/adjust CAR workflow schedule + commit-back step | US1 | G1 |
| T1.3 | Verify CAR workflow `permissions: contents: write` (review item 7) | US1 | G1 |
| T2.1 | Create `.github/workflows/ci.yml` mirroring ADO steps | US2 | G2 |
| T2.2 | Add `dotnet list package --vulnerable --include-transitive` to ci.yml | US2 | G7 |
| T2.3 | Add same vulnerable-package step to `.azuredevops/azure-pipelines.yml` + sync comment headers in both files | US2 | G7 |
| T3.1 | Enable GitHub secret scanning + dependency graph (settings; record in issue) | US2 | G7 |
| T3.2 | Enable GitHub native dependency alerting | US2 | G7 |
| T3.3 | Set required status checks on `main` (settings; record in issue) | US2 | G2 |
| T3.4 | ADO pipeline sync-header cross-reference (if not done in T2.3) | US2 | G2 |
| T4.1 | Write `GLOSSARY.md` | US3 | G3 |
| T4.2 | Write `docs/adr/` ADR-0001…0006 | US3 | G4 |
| T4.3 | ADR amendment rule noted in ADR-0005/0006 + README contributing note | US3 | G4 |
| T5.1 | Split `FrameworkTests.cs` into per-subsystem files; all tests pass | US4 | G5 |
| T5.2 | Wire coverlet coverage collection + advisory CI report (no hard gate) | US4 | G5 |
| T6.1 | Fix `Directory.Build.props` RepositoryUrl/PackageProjectUrl | US5 | G6 |
| T6.2 | Verify `dotnet pack` metadata | US5 | G6 |
| T7.1 | Add `.github/CODEOWNERS` | US6 | G9 |
| T7.2 | Add issue templates (bug, feature) + PR template | US6 | G9 |
| T7.3 | Extend README: architecture, sync, locks, migrations, operations sections | US6 | G10 |

Out of scope (risk-accepted, follow-up runs): R1 Graph resilience/retry policy
(feature run); NuGet publishing pipeline (Q2, user decision needed).

## Issue numbers (materialised 2026-12-12, milestone "Standards gap closure" #1)

Board: https://github.com/users/TheJamLabs/projects/10 (all items Status=Todo)

- Epic E1: **#8** https://github.com/TheJamLabs/JamLabs.SharePoint.Lists/issues/8
- US1 Daily assurance (CAR): **#9**
- US2 GitHub CI / PR checks: **#10**
- US3 Knowledge artifacts: **#11**
- US4 Tests maintainable + coverage: **#12**
- US5 Shipped metadata accurate: **#13**
- US6 Repo hygiene + docs: **#14**

| Work item | Issue |
|---|---|
| T1.1 Vendor CAR kit | #15 |
| T1.2 Verify CAR schedule/commit-back | #16 |
| T1.3 Verify CAR permissions | #17 |
| T2.1 GitHub ci.yml | #18 |
| T2.2 Vulnerable-package step (GitHub) | #19 |
| T2.3 Vulnerable-package step + sync headers (both) | #20 |
| T3.1 Secret scanning + dependency graph | #21 |
| T3.2 Dependency alerting | #22 |
| T3.3 Required status checks on main | #23 |
| T3.4 ADO sync-header cross-reference | #24 |
| T4.1 GLOSSARY.md | #25 |
| T4.2 docs/adr ADR-0001..0006 | #26 |
| T4.3 ADR amendment rule + contributing note | #27 |
| T5.1 Split FrameworkTests.cs | #28 |
| T5.2 Coverlet advisory coverage | #29 |
| T6.1 Fix Directory.Build.props URLs | #30 |
| T6.2 Verify dotnet pack metadata | #31 |
| T7.1 CODEOWNERS | #32 |
| T7.2 Issue + PR templates | #33 |
| T7.3 README architecture/ops sections | #34 |

Access path for later stages: `gh` CLI authenticated as TheJamLabs (GH_TOKEN).

## Risks

- Dual-CI drift — mitigated by sync headers (T2.3/T3.4).
- CAR commit-back permissions — T1.3 verifies.
- Test split may surface latent failures — T5.1 requires full green before merge.
---

# Requirements — helpdesk-integration delivery plan (R1–R7)

Run: feature-project. Inputs: `.agents/research.md` + `.agents/architecture.md` +
`.agents/review.md` (helpdesk sections). Milestone: **Helpdesk integration (R1–R7)** (#2).
Designer stage: **N/A** — this is a headless .NET library; no UI surfaces, no DESIGN.md
contract applies (recorded in `.agents/pipeline.md`).

## Epic E-HD — Helpdesk integration (R1–R7)

As a helpdesk-integration developer, I want the SharePoint Lists framework to support
no-delete schema reconciliation, choice-drift detection, optimistic-concurrency point
reads, selective field updates, PEM certificate auth, queryable item reads, and an
external-token credential seam, so that ticket/message synchronisation can run safely
against production lists.

### User story US-HD1 — Schema sync never deletes columns (R1)
*Helpdesk need: §e9 / R-10 no-delete rule.*
Acceptance criteria:
- [ ] `ProvisioningExecutionMode.ReconcileNoDelete` exists (appended enum member).
- [ ] In that mode, `DeleteColumn` operations are skipped (status Skipped), never executed;
      a warning and a diagnostics event are emitted; the plan still shows the operation.
- [ ] All other operation types behave as in `ApplyAllAllowed`.
- [ ] Existing modes' behaviour unchanged (57 baseline tests still green).

### User story US-HD2 — Choice drift is detected in schema sync (R2)
- [ ] `ExistingColumnSchema` carries `Choices` (optional, appended parameter).
- [ ] `GraphSchemaProvisioningAdapter` reads `choice.choices` from live columns.
- [ ] `SchemaDiffEngine` compares declared vs live choices for Choice columns; drift →
      non-breaking `UpdateColumn` with details `choices.from`, `choices.to`,
      `choices.added`, `choices.removed`, `columnType`.
- [ ] Null Choices on either side → no comparison (backward compatible).
- [ ] `BuildUpdateColumnPayload` emits `choice.choices` for Choice updates.

### User story US-HD3 — Point-read with ETag for optimistic concurrency (R3)
- [ ] `IGraphListClient.GetItemAsync(itemId, ct)` returns the document with ItemId + ETag.
- [ ] 404 → `InvalidOperationException` naming the item id.
- [ ] `ConfiguredSharePointListRepository<T>.GetItemAsync` + `SharePointListRepository<T>`
      passthrough return `T` with ItemId/ETag/Modified populated; diagnostics emitted.
- [ ] Round trip: GetItemAsync → mutate → UpsertAsync sends If-Match (existing path).

### User story US-HD4 — Selective field update (R4)
- [ ] `SharePointEntityMapper.ToDocument<T>(entity, changedFieldNames)` overload writes
      only the named fields (+ special properties); empty set → ArgumentException;
      unknown names ignored (documented).
- [ ] `ConfiguredSharePointListRepository<T>.UpsertAsync(item, changedFieldNames, ct)`
      overload + `SharePointListRepository<T>` passthrough.
- [ ] Full-document `UpsertAsync` unchanged (backward compatible).

### User story US-HD5 — PEM certificate authentication (R5)
- [ ] Options: `CertificatePath`, `CertificateBase64`, `CertificatePassword`.
- [ ] `GraphAccessTokenProvider` prefers base64 PEM, then path PEM, then store thumbprint;
      both PEM inputs set → InvalidOperationException; unparseable PEM → clear error.
- [ ] Validator: certificate mode = thumbprint OR path OR base64; path+base64 together →
      fail (ambiguous); PEM+secret or PEM+MI → multi-source fail; external-token mode waives.
- [ ] `ExpirationMonitor` parses PEM certs and alerts on expiry; unreadable PEM → Error
      alert `certificate-pem-unreadable` (never crashes).
- [ ] `GraphListClientFactory.CreateOptionsSnapshot` copies the new fields.

### User story US-HD6 — Query options on item reads (R6)
- [ ] `GraphItemQueryOptions(Top, Select, OrderBy, Filter)` record with XML docs stating
      verbatim passthrough of Filter/OrderBy (caller owns OData syntax/escaping).
- [ ] `IGraphListClient.GetItemsAsync(GraphItemQueryOptions, ct)` overload; existing
      method delegates. Query built as `$expand=fields` + `$top` + `$select=fields/...`
      (idempotent prefix) + `$orderby` + `$filter`; nextLink pagination preserved.
- [ ] Repository `GetAllAsync(GraphItemQueryOptions, ct)` overload + passthrough.

### User story US-HD7 — External-token credential seam (R7)
- [ ] `SharePointListOptions.TokensSuppliedExternally` (default false).
- [ ] Validator waives TenantId/ClientId/credential-count when true; keeps SiteId/ListId/
      BaseUrl/Scope/ExpirationWarningDays.
- [ ] `UseExternalGraphAccessTokenProvider(Func<string, IGraphAccessTokenProvider>)`
      DI extension (Replace pattern).
- [ ] Default provider with the flag set and no credential → InvalidOperationException
      naming `UseExternalGraphAccessTokenProvider`.

## Exhaustive work list (the coder's contract — ordered by dependency)

| ID | Item | Story | Files (expected) |
|----|------|-------|------------------|
| T1 | ADR-0009: helpdesk integration decisions (no-delete mode, choice-drift classification, additive interface members, explicit changed-field API, PEM precedence, query passthrough, external-token seam) | all | `docs/adr/ADR-0009-helpdesk-integration.md` (new) |
| T2 | R1: `ReconcileNoDelete` enum member + orchestrator skip branch (warning + diagnostics + result) | US-HD1 | `Abstractions/Provisioning/ProvisioningContracts.cs`, `Provisioning/ProvisioningOrchestrator.cs` |
| T3 | R2: `ExistingColumnSchema.Choices` + adapter reads `choice.choices` + diff engine comparison + update payload | US-HD2 | `Abstractions/.../ProvisioningContracts.cs`, `Provisioning/GraphSchemaProvisioningAdapter.cs`, `Provisioning/SchemaDiffEngine.cs` |
| T4 | R3: `GetItemAsync` on client interface + implementation + repositories | US-HD3 | `Graph/IGraphListClient.cs`, `Graph/GraphSharePointListClient.cs`, `Repositories/ConfiguredSharePointListRepository.cs`, `Repositories/SharePointListRepository.cs` |
| T5 | R4: selective `ToDocument` overload + repository `UpsertAsync` overload | US-HD4 | `Mapping/SharePointEntityMapper.cs`, `Repositories/ConfiguredSharePointListRepository.cs`, `Repositories/SharePointListRepository.cs` |
| T6 | R5: PEM options + provider precedence + validator + monitor + snapshot copy | US-HD5 | `Options/SharePointListOptions.cs`, `Graph/GraphAccessTokenProvider.cs`, `Validation/SharePointListOptionsValidator.cs`, `Monitoring/ExpirationMonitor.cs`, `Graph/GraphListClientFactory.cs` |
| T7 | R6: `GraphItemQueryOptions` + client overload + query builder + repository overload | US-HD6 | `Graph/GraphItemQueryOptions.cs` (new), `Graph/IGraphListClient.cs`, `Graph/GraphSharePointListClient.cs`, `Repositories/*` |
| T8 | R7: `TokensSuppliedExternally` + validator waiver + `UseExternalGraphAccessTokenProvider` + fail-closed message | US-HD7 | `Options/SharePointListOptions.cs`, `Validation/SharePointListOptionsValidator.cs`, `Graph/GraphAccessTokenProvider.cs`, `DependencyInjection.cs` |
| T9 | Tests: one new test file per story (ProvisioningNoDeleteTests, SchemaChoiceDriftTests, GraphPointReadTests, SelectiveUpdateTests, PemCertificateTests, GraphQueryOptionsTests, ExternalTokenSeamTests) + snapshot-copy test | all | `tests/JamLabs.SharePoint.Lists.Tests/*.cs` (new) |
| T10 | GLOSSARY.md: add terms (no-delete reconciliation, choice drift, point-read, selective update, PEM credential, external-token mode) | all | `GLOSSARY.md` |
| T11 | README: document the seven capabilities with short usage snippets | all | `README.md` |

## Issue numbers (materialised 2026-12-16, milestone "Helpdesk integration (R1-R7)" #2)

| Item | Issue |
|------|-------|
| Epic E-HD | #42 |
| US-HD1 (R1) | #43 |
| US-HD2 (R2) | #44 |
| US-HD3 (R3) | #45 |
| US-HD4 (R4) | #46 |
| US-HD5 (R5) | #47 |
| US-HD6 (R6) | #48 |
| US-HD7 (R7) | #49 |
| T1 ADR-0009 | #50 |
| T2 R1 no-delete mode | #51 |
| T3 R2 choices/drift | #52 |
| T4 R3 point-read | #53 |
| T5 R4 selective update | #54 |
| T6 R5 PEM certificates | #55 |
| T7 R6 query options | #56 |
| T8 R7 external-token seam | #57 |
| T9 tests | #58 |
| T10 GLOSSARY | #59 |
| T11 README | #60 |

Board: project board sync recorded in `.agents/pipeline.md` (gate record).

## Risks

- Additive public-surface changes (documented in ADR-0009 + PR notes).
- PEM parsing behaviour differs per platform; .NET 10 `CreateFromPem` is cross-platform —
  tests use a generated self-signed cert to prove the parse path.
- Choice-drift details keys are new contract surface for `SchemaReconciliationOperation.Details`.
