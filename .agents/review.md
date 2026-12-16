# Review — challenge of research + architecture (onboarding run)

Reviewed: `.agents/research.md`, `.agents/architecture.md`. Verdict:
**assessment accepted with corrections** — no Blocking-level weaknesses in
the gap plan; several factual corrections and one overengineering flag.

## Corrections to research.md (factual)

1. **R2 is wrong as stated.** `SharePointListRepository<T>` is registered
   `AddTransient` (`DependencyInjection.cs:88`), not singleton. The
   all-singleton claim applies only to the infrastructure services, which is
   fine. Fix the research text; no design change needed. The underlying
   question (statelessness) is answered: the repository delegates to
   `ConfiguredSharePointListRepository<T>` and holds no mutable state.
2. **G7 severity is double-counted.** Research lists G7 (no scanning steps)
   as should-fix while architecture says it is "covered by A1/A3". Keep G7 in
   the backlog but scope it to the *incremental* part not covered by CAR:
   `dotnet list package --vulnerable` steps and GitHub native settings
   (secret scanning, dependency graph). Otherwise the backlog double-books it.

## Challenges to architecture.md

3. **A5 coverage gate — overengineering flag.** A hard coverage gate on a
   library whose tests are being reorganised in the same milestone can block
   the pipeline for reasons unrelated to correctness. Recommendation: ship
   coverage *collection* + advisory reporting in this milestone; make any
   hard gate a separate, later decision by the maintainers. The design
   already allows this — make it the default, not an option.
4. **A2/A1 ordering is fine but the PR-check requirement needs a home.**
   "Required status checks" on `main` is a GitHub *settings* action, not a
   workflow file. Add it explicitly to A3's settings checklist so G2's
   "PR checks" goal is actually enforced, not just available.
5. **ADR-0005/0006 written before implementation.** The ADRs record design
   decisions made in this run — acceptable (ADRs record decisions, not
   merges), but the implementation run must not silently deviate; if it
   does, it must amend the ADR. State this in the requirements.
6. **Dual-CI drift (mitigation accepted).** Keeping ADO and GitHub step lists
   identical is good, but nothing enforces it. Cheap mitigation: a comment
   header in each pipeline pointing at the other ("keep in sync with ...").
   Add to A2/A3 tasks.
7. **Missing requirement: CAR commit-back permissions.** The GitHub Actions
   CAR workflow commits the record back to the repo; the default
   `GITHUB_TOKEN` may lack write permission depending on repo settings.
   The implementation run must verify `permissions: contents: write` in the
   installed workflow (the template may already set it — verify, don't assume).

## Not challenged (accepted as-is)

- Keep ADO as production CI; no migration. Correct scope call.
- No `src/` behaviour changes in this milestone. Correct.
- G6 metadata fix, G3 glossary, G4 ADRs, G9/G10 hygiene: severities right.
- Risk-accepted R1 (no Graph resilience policy) → follow-up feature run:
  right routing; it is a framework behaviour change, not a standards gap.

## Unresolved critiques

- None Blocking. Items 3, 4, 6, 7 are fix-forward instructions for the
  product-manager work list (they change task wording, not the plan shape).
---

# Review — helpdesk-integration design challenge

Run: feature-project. Input: `.agents/architecture.md` (helpdesk section). Verdict:
**accepted with corrections** — no Blocking-level weaknesses; five corrections folded
into the work list below.

## Challenges and resolutions

1. **R1 — is a new enum member the right hook vs the dead `IProvisioningConflictPolicy`?**
   Challenge: the brief offers "a policy hook that suppresses DeleteColumn" as an
   alternative; the design picks an enum mode and leaves the policy interface dead.
   Resolution: enum mode accepted. The policy interface is about Conflict overrides;
   overloading it would change Conflict semantics with no requirement. The dead interface
   stays dead and is recorded as risk-accepted debt. **Correction:** the skip must emit a
   warning AND a diagnostics event (mirroring the ApplyNonBreaking skip), not just a
   result row — operators must see suppressed deletes in telemetry.

2. **R2 — choice-drift breaking classification.**
   Challenge: removing a choice that items still reference could orphan data; is
   UpdateColumn (non-breaking) safe?
   Resolution: accepted with a correction. Graph PATCH of `choice.choices` does not
   delete item values; SharePoint keeps them. But the diff details must make removals
   visible: add `choices.removed` / `choices.added` detail keys (in addition to
   `choices.from`/`choices.to`) so operators can see exactly what changed. The executor
   only needs `choices.to`.

3. **R3 — additive `IGraphListClient` member is a breaking change for external
   implementors.**
   Challenge: the interface is public; adding `GetItemAsync` breaks out-of-tree mocks.
   Resolution: accepted. The framework is pre-1.0 (0.1.0-dev), the sole implementor is
   in-repo, and the alternative (separate `IGraphItemClient` interface) doubles the
   surface for no consumer benefit. **Correction:** document the additive members in
   ADR-0009 and the PR release notes.

4. **R4 — empty changed-field set throws; unknown names ignored.**
   Challenge: inconsistent error posture (throw vs ignore).
   Resolution: accepted as designed — empty set is a caller bug (throw ArgumentException);
   unknown names are defensive no-ops because the set may legitimately name fields the
   model does not map (e.g. shared change lists across models). Documented in XML docs.

5. **R5 — validator counts PEM+thumbprint as one mode; is that right?**
   Challenge: two certificate inputs set could mean two different certs.
   Resolution: accepted — when both are set, PEM wins at credential time (precedence
   documented), so counting them as one mode matches runtime behaviour. **Correction:**
   the validator must reject `CertificatePath` + `CertificateBase64` together as an
   ambiguous configuration (fail with a clear message) rather than silently preferring
   base64. Precedence applies only PEM-vs-thumbprint.

6. **R6 — `$select` prefixing and raw passthrough.**
   Challenge: callers may pass `Title` or `fields/Title`; raw `$filter` passthrough is an
   injection-shaped API.
   Resolution: accepted with correction — `GraphItemQueryOptions` XML docs must state
   that Filter/OrderBy are passed through verbatim and the caller owns OData syntax and
   value escaping (the framework does not parse OData). Select names get the `fields/`
   prefix applied idempotently (already-prefixed names untouched).

7. **R7 — flag-only configuration fails at token time.**
   Challenge: `TokensSuppliedExternally = true` without the DI replacement passes
   validation then fails at first use — late failure.
   Resolution: accepted — the failure message must name the exact remedy
   (`UseExternalGraphAccessTokenProvider`). This is the fail-closed default the design
   wants; validation cannot check DI registrations.

8. **General — `GraphListClientFactory.CreateOptionsSnapshot` field-by-field copy.**
   Challenge: four new options must be copied there or they silently vanish for
   repository-created clients.
   Resolution: added as an explicit work-list item (T6) with a test asserting the
   snapshot carries the new fields.

## Verdict

No Blocking weaknesses → no architect rework round. Corrections 1, 2, 5, 6, 8 are
work-list items; 3, 4, 7 are documentation obligations carried into the coder contract.
