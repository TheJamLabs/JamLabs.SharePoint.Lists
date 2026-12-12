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
| **CAR** | Continuous Assurance Record — the dated JSON evidence record under `.agents/car/` written daily by `scripts/car/car-scan.py` and verified by `scripts/car/verifier.py` (ADR-0005). |
| **Graph resilience policy** | The standard resilience handler (retry with exponential backoff + jitter, circuit breaker, timeouts) attached to the named Graph HttpClient; absorbs transient Graph failures (429, 5xx, socket faults) before they reach callers. Defaults and overrides in `GraphResilienceDefaults` (ADR-0007). |

Related artifacts: ADRs in [`docs/adr/`](docs/adr/), pipeline contract in
[`QWEN.md`](QWEN.md).