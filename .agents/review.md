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