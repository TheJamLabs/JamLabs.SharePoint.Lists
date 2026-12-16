# ADR-0005: CAR daily assurance pipeline

- Status: accepted (amended 2026-12-16 — see Amendment 1)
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

_The commit-back behaviour was superseded by Amendment 1 (2026-12-16);
the record is now retained as a workflow run artifact._

## Alternatives considered

- ADO-only CAR (`azure-pipelines-daily.yml` template): rejected as sole
  mechanism — the repo's primary remote is GitHub and the standard's check
  tooling targets the GitHub workflow. The ADO template remains documented
  if CI later moves wholly to ADO.
- No CAR, manual audits: rejected — violates the standard (Blocking gap G1).

## Consequences

- ~~A dated CAR record appears under `.agents/car/` after the first scheduled
  or dispatched run.~~ Superseded by Amendment 1: the record is a workflow
  run artifact, not a commit on main.
- The workflow needs `contents: write`; verified in the installed file, not
  assumed. Superseded by Amendment 1: `contents: read` suffices.

## Amendment rule

The implementation run must amend this ADR rather than silently deviate:
changes to scan scope, schedule, verifier semantics or commit-back
behaviour land here first, then in the workflow.

## Amendment 1 (2026-12-16): CAR record is a run artifact, not committed

- Status: accepted
- Decided by: implementation run, issue #23 (user decision after the
  protected-branch investigation)

### Context

The original decision commits the dated CAR record back to `main` from
the workflow itself. On this repository that is not achievable:

- `main` is protected with the required status check `build`
  (`enforce_admins: false`). The workflow's direct `git push` is rejected
  by the protected-branch hook (`GH006: Required status check "build" is
  expected`, run 49730796915), and the GitHub Contents API write by the
  job's `GITHUB_TOKEN` actor is rejected the same way
  (`HTTP 409: Required status check "build" is expected`, run
  49757268358). A direct push cannot carry the `build` check, so the
  commit-back can never succeed under this protection.
- A ruleset bypass for the GitHub Actions actor was investigated and is
  unavailable on this personal repository: GitHub rejects the bypass actor
  with "must be part of the ruleset source or owner organization", and the
  available token cannot configure ruleset bypass actors at all.

### Decision

Drop the commit-back. The CAR record and its evidence are retained as a
**workflow run artifact** uploaded by `actions/upload-artifact@v4` under
the name `car-record-<run_id>-attempt-<run_number>` (retention 30 days),
downloadable from each run of `.github/workflows/assurance-daily.yml`.
The workflow's `permissions` drop to `contents: read`. The "Commit CAR
record back" step is removed.

Exit semantics are unchanged: findings never fail the job; an inadmissible
CAR does (the independent verifier step still fails the run).

### Alternatives considered

- Temporary unprotect / re-protect around each run: rejected — must be
  repeated for every daily run and weakens protection in the window.
- Ruleset bypass actor for the Actions integration: rejected — GitHub
  rejects the actor on a personal repository (see Context).
- Branch + auto-merge for the record: rejected — adds a second pipeline
  run per day and still races the `build` requirement.

### Consequences

- The durable CAR history lives in workflow run artifacts (30-day
  retention), not in git history. If longer retention or git history is
  ever required, the protection model must change first (e.g. move the
  repository to an organisation where a ruleset bypass is available).
- The `assurance` job context cannot become a required status check that
  gates commits; it remains a signal via run status and artifacts. Issue
  #23's original goal (require the CAR check on main) is closed as not
  achievable under the current protection model.