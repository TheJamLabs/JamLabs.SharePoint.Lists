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