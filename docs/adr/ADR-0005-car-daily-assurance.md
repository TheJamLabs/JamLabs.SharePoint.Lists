# ADR-0005: CAR daily assurance pipeline

- Status: accepted
- Date: 2026-12-12
- Decided by: standards gap-closure implementation run (design: `.agents/architecture.md` §A1)

## Context

The house standard requires a Continuous Assurance Record (CAR): daily
evidence that the repository's scanners ran, with an independent verifier
so a broken assurance pipeline is visible within 24h. Gap G1 (Blocking):
the repository had no CAR at all.

## Decision

Vendor the assurance kit (`scripts/car/{car-scan.py, verifier.py,
car.schema.v0.1.json}`) and run `.github/workflows/assurance-daily.yml`
daily (cron 04:04 UTC, plus `workflow_dispatch`). The workflow installs
scanners on the runner (pip-audit, trivy, gitleaks — versions pinned),
runs `car-scan.py`, writes the dated record under `.agents/car/`, verifies
it with `verifier.py`, and commits the record back with
`permissions: contents: write`.

Findings never fail the job; an **inadmissible** CAR does (missing
evidence, stale record, unaccountable acceptance).

## Alternatives considered

- ADO-only CAR (`azure-pipelines-daily.yml` template): rejected as sole
  mechanism — the repo's primary remote is GitHub and the standard's check
  tooling targets the GitHub workflow. The ADO template remains documented
  if CI later moves wholly to ADO.
- No CAR, manual audits: rejected — violates the standard (Blocking gap G1).

## Consequences

- A dated CAR record appears under `.agents/car/` after the first scheduled
  or dispatched run.
- The workflow needs `contents: write`; verified in the installed file, not
  assumed.

## Amendment rule

The implementation run must amend this ADR rather than silently deviate:
changes to scan scope, schedule, verifier semantics or commit-back
behaviour land here first, then in the workflow.