# ADR-0006: Dual CI — Azure DevOps build/test/pack + GitHub PR checks/CAR

- Status: accepted
- Date: 2026-12-12
- Decided by: standards gap-closure implementation run (design: `.agents/architecture.md` §A2)

## Context

Gap G2 (Blocking): the repository's CI is Azure DevOps only, so GitHub pull
requests get no status checks and PR review evidence is invisible on GitHub.
Migrating away from ADO was out of scope (it is the existing production CI).

## Decision

Run **both** pipelines with identical steps:

- **Azure DevOps** (`.azuredevops/azure-pipelines.yml`) keeps build/test/pack
  on `main` + PR triggers — unchanged role.
- **GitHub Actions** (`.github/workflows/ci.yml`) runs on PR + push to
  `main`: setup .NET 10, restore, build Release, test, vulnerable-package
  audit (`dotnet list package --vulnerable --include-transitive`), pack.
  GitHub additionally hosts the CAR daily workflow (ADR-0005).

Both pipeline files carry a "KEEP IN SYNC" comment header naming the other
file, so drift is visible at the top of either file.

## Alternatives considered

- Migrate wholly to GitHub Actions, drop ADO: rejected — ADO is existing
  production CI; migration is a separate decision.
- GitHub checks only on PRs, no push trigger: rejected — `main` branch
  protection needs a check that runs on the branch itself.
- Divergent step sets per platform: rejected — drift risk outweighs any
  platform-specific convenience.

## Consequences

- Two pipelines must be changed together; the sync headers and this ADR make
  that obligation explicit.
- Coverage collection (T5.2) is wired as an ADVISORY report in CI, not a
  hard gate; a hard gate is a separate maintainer decision.

## Amendment rule

The implementation run must amend this ADR rather than silently deviate:
changing which platform runs which steps, or dropping one platform, lands
here first, then in the pipeline files.