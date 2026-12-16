# GLOSSARY — JamLabs.SharePoint.Lists domain vocabulary

Owned by the Architect per `QWEN.md`. All pipeline stages and code use these
terms in names and prose.

| Term | Definition |
|------|------------|
| **List model** | A consumer POCO type mapped to a SharePoint list item via `SharePointAttributes` metadata; the generic parameter `T` of `SharePointListRepository<T>`. |
| **Org key** | The string identifier of a configured Microsoft 365 tenant/site within the multi-org builder (`SharePointConfigurationBuilder`); resolves per-org clients, repositories and credentials. The default registration uses the implicit default org key. |
| **Sync endpoint** | An `ISyncEndpoint<T>` — a named set of items the `SharePointSyncEngine` diffs against another endpoint (add/update/delete/conflict buckets). |
| **Conflict resolution** | The policy applied when both sync endpoints changed the same item; the framework default is `LastWriterWinsConflictResolver` (ADR-0002), pluggable per sync run. |
| **Migration plan** | A registered, versioned chain of migration steps (`MigrationPlanRegistry` / `MigrationPlanResolver`) executed by `MigrationExecutor`, with history recorded in a migration history store. |
| **Schema diff** | The reconciliation plan produced by `SchemaDiffEngine` comparing a desired schema inventory against the live SharePoint schema; destructive entries require approval per ADR-0001. |
| **Distributed lock** | A coordination primitive (`IDistributedLockProvider`) preventing concurrent schema/migration operations across processes; providers: File, Graph, NoOp (ADR-0003). |
| **CAR** | Continuous Assurance Record — the dated JSON evidence record written daily by `scripts/car/car-scan.py` and verified by `scripts/car/verifier.py`; retained as a workflow run artifact, not committed to main (ADR-0005, Amendment 1). |
| **Graph resilience policy** | The standard resilience handler (retry with exponential backoff + jitter, circuit breaker, timeouts) attached to the named Graph HttpClient; absorbs transient Graph failures (429, 5xx, socket faults) before they reach callers. Defaults and overrides in `GraphResilienceDefaults` (ADR-0007). |
| **No-delete reconciliation** | `ProvisioningExecutionMode.ReconcileNoDelete`: schema reconciliation that applies every allowed operation except `DeleteColumn`, which is reported as Skipped with the drift still visible in the plan; serves the helpdesk no-delete rule (ADR-0009). |
| **Choice drift** | A difference between the declared choices of a choice column and the live column's `choiceChoices`; surfaced by `SchemaDiffEngine` as a non-breaking `UpdateColumn` with `choices.from`/`choices.to`/`choices.added`/`choices.removed` details (ADR-0009). |
| **Point read** | `IGraphListClient.GetItemAsync(itemId)` — a single-item GET returning the item with its ETag, enabling optimistic concurrency (`If-Match`) on ticket save (ADR-0009). |
| **Selective field update** | A write that patches only the columns the caller changed (`SharePointEntityMapper.ToDocument(record, changedFields)`), avoiding clobbering untouched columns (ADR-0009). |
| **PEM certificate credential** | Client credential supplied as PEM text via `CertificatePath` or `CertificateBase64` (base64 preferred), optionally with `CertificatePassword`; for Flex Consumption SKU and Key Vault export paths where X509Store thumbprints are unavailable (ADR-0009). |
| **External token mode** | `SharePointListOptions.TokensSuppliedExternally` + `UseExternalGraphAccessTokenProvider`: tokens supplied by the host application (W-041 bridge pattern); the validator waives the credential-source requirement but still requires resource fields (ADR-0009). |
| **Graph query options** | `GraphItemQueryOptions` (`$top`, `$select`, `$orderby`, `$filter`) applied to `GetItemsAsync` for paging and projection in ticket/message listings (ADR-0009). |

Related artifacts: ADRs in [`docs/adr/`](docs/adr/), pipeline contract in
[`QWEN.md`](QWEN.md).