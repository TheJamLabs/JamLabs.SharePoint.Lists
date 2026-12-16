# ADR-0009: Helpdesk integration decisions (R1–R7)

- Status: accepted
- Date: 2026-12-16
- Decided by: helpdesk-integration feature run (epic #42; issues #43–#60)

## Context

A helpdesk integration (ticket/message synchronisation against SharePoint lists)
surfaced seven framework gaps (requirements R1–R7 from the delivery brief):

1. **R1** — schema reconciliation could delete columns (`DeleteColumn` executes under
   `ApplyAllAllowed`); the helpdesk no-delete rule (§e9 / R-10) needs a mode that
   suppresses deletions.
2. **R2** — `ExistingColumnSchema` carried no choices, so choice drift between the
   declared schema and the live column was invisible to `SchemaDiffEngine`.
3. **R3** — optimistic concurrency (If-Match) on ticket save needs a point-read that
   returns the item with its ETag; previously the only read was the full list.
4. **R4** — repository upserts mapped every `[SharePointField]` property, clobbering
   columns the caller did not change (PatchRowCoreAsync semantics needed).
5. **R5** — certificate auth supported only X509Store thumbprints; the Flex Consumption
   SKU / Key Vault export path (runbook step 8.2) supplies PEM.
6. **R6** — `GetItemsAsync` had no query options (`$top`, `$select`, `$orderby`,
   `$filter`); ticket/message listing needs paging and projection.
7. **R7** — the W-041 bridge pattern supplies tokens externally; the options validator's
   `credentialModeCount != 1` rule and required TenantId/ClientId blocked bridging
   without emptying fields.

Interacts with ADR-0007 (Graph resilience): R1/R4 change what the client sends, not the
retry policy; PATCH idempotency and If-Match semantics are unchanged.

## Decision

All seven capabilities ship as **additive, opt-in** public surface; existing defaults and
behaviour are unchanged.

### R1 — `ProvisioningExecutionMode.ReconcileNoDelete`

A new execution mode (appended enum member). In this mode `DeleteColumn` operations are
**skipped with a warning and a diagnostics event**, never executed; the reconciliation
plan still shows the operation so drift stays visible. All other operation types behave
as in `ApplyAllAllowed`. The dead `IProvisioningConflictPolicy` interface is left as-is
(risk-accepted debt): it governs Conflict overrides, not delete suppression, and
reviving it would change Conflict semantics with no requirement behind it.

### R2 — choices on `ExistingColumnSchema`, drift as non-breaking update

`ExistingColumnSchema` gains an optional `Choices` member (appended positional
parameter — source-compatible). `GraphSchemaProvisioningAdapter` reads `choice.choices`
from live columns. `SchemaDiffEngine` compares declared vs live choices only when both
are Choice columns with non-null `Choices` (null = "not declared/unknown", no
comparison — backward compatible with hand-built inventories). Drift produces a
**non-breaking `UpdateColumn`** with details `choices.from`, `choices.to`,
`choices.added`, `choices.removed`, `columnType`. Rationale: Graph PATCH of
`choice.choices` is allowed and does not delete item data; SharePoint keeps existing
values, so blocking would make choice maintenance unusable. Removals are surfaced in
the details for operator review, not blocked.

### R3 — `IGraphListClient.GetItemAsync` (additive member)

`GetItemAsync(string itemId, CancellationToken)` returns the item document with
`ItemId` + `ETag`; 404 maps to `InvalidOperationException` naming the item id.
Repositories expose `GetItemAsync` passthroughs. Optimistic-concurrency flow:
point-read → mutate POCO → `UpsertAsync` (ETag round-trips through the mapper; the
existing If-Match + 412 handling applies). Adding a member to the public
`IGraphListClient` is a breaking change for out-of-tree implementors; accepted because
the framework is pre-1.0 (0.1.0-dev), the sole implementor is in-repo, and a separate
interface would double the surface for no consumer benefit. Documented in release notes.

### R4 — explicit changed-field API (no dirty tracking)

`SharePointEntityMapper.ToDocument<T>(entity, changedFieldNames)` writes only the named
fields (plus the ItemId/ETag/Modified special properties). An empty set throws
`ArgumentException` (nothing to write is a caller bug); unknown names are ignored
(defensive no-op — a shared change list may legitimately name fields the model does not
map). `ConfiguredSharePointListRepository.UpsertAsync` gains a changed-field overload;
the full-document overload is unchanged. Reflection-based dirty tracking was rejected:
POCOs are detached, no change tracker exists, and inference from defaults is unsafe.

### R5 — PEM certificate options with documented precedence

`SharePointListOptions` gains `CertificatePath`, `CertificateBase64`,
`CertificatePassword`. Credential precedence in `GraphAccessTokenProvider`:
managed identity → client secret → **PEM (base64 preferred over path)** → store
thumbprint. Both PEM inputs set together → `InvalidOperationException` (ambiguous);
PEM alongside thumbprint counts as ONE certificate mode (matches runtime precedence).
The validator rejects `CertificatePath` + `CertificateBase64` together and counts
PEM-with-secret or PEM-with-managed-identity as multi-source. PEM parseability is not
checked at validation time (IO side effect); parse errors surface at first token
acquisition with a clear message. `ExpirationMonitor` parses PEM certs for expiry
alerts; an unreadable PEM produces an Error alert (`certificate-pem-unreadable`) and
never crashes the monitoring pass.

### R6 — `GraphItemQueryOptions` verbatim passthrough

New record `GraphItemQueryOptions(Top, Select, OrderBy, Filter)`. `Filter` and `OrderBy`
are passed through **verbatim** — the caller owns OData syntax and value escaping; the
framework does not parse OData. `Select` names get the `fields/` prefix applied
idempotently (already-prefixed names untouched). `Top` maps to `$top` (per-page in
Graph); the `@odata.nextLink` pagination loop is preserved. Exposed as a
`GetItemsAsync(GraphItemQueryOptions, ct)` overload; the existing method delegates.

### R7 — `TokensSuppliedExternally` flag + DI provider replacement

`SharePointListOptions.TokensSuppliedExternally` (default false). When true, the
validator waives TenantId/ClientId and the credential-mode-count check but keeps
SiteId/ListId/BaseUrl/Scope/ExpirationWarningDays (they address the resource, not the
credential). The seam: `UseExternalGraphAccessTokenProvider(Func<string,
IGraphAccessTokenProvider>)` DI extension (Replace pattern, like
`UseGraphMigrationHistoryStore`). Fail-closed default: the flag alone passes validation
but the default provider throws `InvalidOperationException` at token time naming
`UseExternalGraphAccessTokenProvider` — validation cannot inspect DI registrations, so
the remedy is named at the point of failure.

## Alternatives considered

- **R1:** revive `IProvisioningConflictPolicy` as the suppression hook — rejected (see
  above). Suppress deletes inside `SchemaDiffEngine` (plan-level) — rejected: the plan
  must keep showing the drift; only execution is suppressed.
- **R2:** classify choice drift as Conflict (breaking) — rejected: Graph allows PATCHing
  choices without data loss.
- **R3:** separate `IGraphItemClient` interface — rejected: doubles the surface.
- **R4:** reflection dirty-tracking / snapshot-diff — rejected: detached POCOs.
- **R5:** require thumbprint even for PEM — rejected: Flex Consumption/Key Vault export
  has no store; PEM is the native format there.
- **R6:** parse/validate OData in the framework — rejected: injection-shaped and
  brittle; passthrough with documented responsibility is honest.
- **R7:** auto-detect external tokens — rejected: magic; explicit flag + DI replacement
  is fail-closed and greppable.

## Consequences

- New public surface: `ReconcileNoDelete`, `ExistingColumnSchema.Choices`,
  `IGraphListClient.GetItemAsync`, `IGraphListClient.GetItemsAsync(GraphItemQueryOptions, ct)`,
  `GraphItemQueryOptions`, `SharePointEntityMapper.ToDocument` overload, repository
  `GetItemAsync` / selective `UpsertAsync` / query `GetAllAsync` overloads,
  `CertificatePath`/`CertificateBase64`/`CertificatePassword`/`TokensSuppliedExternally`
  options, `UseExternalGraphAccessTokenProvider`.
- Out-of-tree `IGraphListClient` implementors must add the two new members (pre-1.0,
  documented here and in release notes).
- Consumers switching exhaustively on `ProvisioningExecutionMode` get a compile warning
  for the new member — acceptable, documented.
- The credential surface grows (three PEM inputs); validator keeps exactly-one semantics
  and the monitor never crashes on unreadable PEM.

## Amendment rule

Changing the delete-suppression semantics, the choice-drift classification, the PEM
precedence, the query passthrough contract, or the external-token seam lands in this ADR
first (amendment note or superseding ADR), then in code.