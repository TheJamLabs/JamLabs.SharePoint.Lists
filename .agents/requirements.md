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