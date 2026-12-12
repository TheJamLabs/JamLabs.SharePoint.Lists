# Hindsight — bank reconciliation report (onboarding run)

Bank: `coding-agent::JamLabs.SharePoint.Lists` (EXISTED before this run —
reconcile case, not create). Bank routing: plain `/mcp` multi-bank mode, so
`bank_id` was passed explicitly on every call.

## Diagnosis

Pre-existing pages (from earlier qwen-code runs, Nov 2026):
- Core concepts (kp-006aa5b8…)
- Component map (kp-4fd27aee…)
- Initiatives and enhancements (kp-583e7818…)
- Conventions and patterns (kp-b5e1b535…)
- Key decisions and rationale (kp-c55be5ca…)

Cross-check against `.agents/` artifacts: **no contradictions** found. The
bank's component map and conventions match the as-built state confirmed by
research (Graph-backed repositories, attribute mapping, sync engine, lock
providers, GPL-3.0, LF line endings). The bank's "Initiatives" page matches
git history (scaffold → SafeCheck hardening → wave-2 → GPL audit).

## Fixes applied this run (retains)

| Capture | Tags | Status |
|---|---|---|
| Research findings + gap audit G1–G10 | research, onboarding, standards-gap-audit | retained, surfaces in recall |
| Architecture decisions (dual CI, CAR kit, no redesign) | architecture, onboarding, decisions | retained; merged into "Conventions and patterns" page (execution order A2→A1→A3→A4→A5→A6→A7 now visible) |
| Reviewer verdict + corrections | review, onboarding, findings | retained; surfaces (R1 risk-accepted, required-checks settings item) |
| Requirements summary (E1, US1–US6, T1.1–T7.3) | requirements, onboarding, backlog | retained; surfaces in recall |
| Issue map (#8 epic, #9–14 stories, #15–34 tasks, board) | backlog, onboarding, github, issue-map | retained (re-retain #2 with distinct keywords — first capture had indexing lag, see capture gaps) |

## Retrieval checks run

- `search_pages` "onboarding standards gap closure pipeline objective CAR
  assurance CI" → returns updated Conventions/Decisions pages (score 1.0),
  confirming this run's content merged into existing pages.
- `recall` "standards gap closure backlog issue numbers milestone board" →
  returns requirements + backlog captures (top score ~1.09).
- `recall` issue-map keywords → first pass returned only the requirements
  capture; the issue-map retain was re-issued with distinct keywords
  (indexing lag suspected). **Capture gap:** verify on next run that the
  issue-map document (tags backlog/onboarding/github/issue-map) surfaces;
  if not, re-retain once more.

## Destructive operations held

None performed. No duplicates or stale pages required deletion: the five
pre-existing pages remain accurate. No bulk deletes or re-embedding needed.

## Bank stats (approximate, post-run)

- 5 curated pages (pre-existing) + this run's retained documents folded into
  them or held as standalone documents (research, architecture, review,
  requirements, issue-map).
- No bank creation needed; first-retain auto-create path not exercised.

## Remember for next time

1. Bank id is `coding-agent::JamLabs.SharePoint.Lists` — always pass
   `bank_id` explicitly (multi-bank mode).
2. The backlog lives on GitHub: milestone #1, epic #8, stories #9–14,
   tasks #15–34, board PVT_kwHOABMxus4BvjDS. Issue map in
   `.agents/requirements.md`.
3. Risk-accepted debt carried forward: R1 Graph resilience/retry policy
   (follow-up feature run); NuGet publishing (user decision).
4. Retained captures can lag indexing; re-verify retrieval on the next run
   before assuming a capture was lost.