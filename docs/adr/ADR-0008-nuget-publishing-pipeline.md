# ADR-0008: NuGet publishing pipeline — prepared, gated, not activated

- Status: accepted (pipeline prepared; activation pending a human decision)
- Date: 2026-12-12
- Decided by: NuGet publishing preparation run (PR #39; activation tracker
  issue #38; user directive: "yes but prep, don't activate until I say")

## Context

`JamLabs.SharePoint.Lists` is packed by CI (`dotnet pack` in
`.github/workflows/ci.yml` and the Azure DevOps pipeline) but no pipeline
publishes it to nuget.org. The package metadata (`PackageId`, license,
repository URLs) is already correct via `Directory.Build.props`, and the
user wants a publishing pipeline ready to go, but explicitly required that
nothing be activated: no secrets created, no NuGet.org configuration done,
no package pushed until a human enables it.

## Decision

Add `.github/workflows/publish.yml` — an **inert by default** publishing
pipeline — plus tag-derived package versioning in `Directory.Build.props`.
Activation is a separate, explicit human act (checklist below).

**Trigger.** Push of a `v*` tag (e.g. `v1.0.0`), or manual
`workflow_dispatch` whose `publish` input defaults to `dry-run` and must be
set to exactly `publish` to proceed.

**Versioning/tagging convention.** The release tag is the single source of
truth for the published version: `Directory.Build.props` derives
`VersionPrefix` from `GITHUB_REF_NAME` when it starts with `v` (stripping
the leading `v`), and clears the version suffix. Without a tag (local/dev
packs, PR CI) the package falls back to `0.1.0-dev`, which nuget.org
accepts but which is never pushed by the publish workflow.

**Auth method chosen: NuGet trusted publishing (OIDC).** The workflow uses
`NuGet/login@v1` to exchange the job's GitHub OIDC token for a short-lived
NuGet API key, scoped by a trusted-publisher registration on nuget.org
(owner `TheJamLabs`, repository `JamLabs.SharePoint.Lists`, workflow
`publish.yml`, environment `nuget-publish`). No long-lived credential is
stored in this repository. The workflow requests `id-token: write` for this
purpose only.

**Alternative (documented, not wired): API-key secret.** If trusted
publishing is ever unavailable, a maintainer can instead create repository
secret `NUGET_API_KEY` (a scoped nuget.org key), add a `dotnet nuget push`
step using `--api-key ${{ secrets.NUGET_API_KEY }}` in place of the
`NuGet/login` step, and remove `id-token: write`. This switch is recorded
here so the change is an amendment, not an improvisation.

**Gating — four independent gates, all required to push:**

1. Repository variable `NUGET_PUBLISH_ENABLED` must be exactly `true`;
   otherwise the job is skipped entirely (job-level `if`).
2. The job targets the `nuget-publish` GitHub environment, which a
   maintainer must create in repository settings; until then runs pause
   there awaiting manual approval, and once created it can carry required
   reviewers.
3. Manual dispatch runs exit before packing/pushing unless the `publish`
   input is exactly `publish`.
4. NuGet trusted publishing only succeeds once the trusted-publisher
   registration exists on nuget.org; without it the login step fails and
   nothing is pushed.

**Sanity checks in-pipeline.** The publish job re-runs restore, Release
build, tests, the vulnerable-package audit (same command as CI), and a
secret sanity check (grep for credential-looking literals in tracked
source) before packing — consistent with the repo's existing CI style.

## Activation checklist (what a human must do, in order)

1. **nuget.org:** ensure the `TheJamLabs` account (or the owning org/user)
   can publish `JamLabs.SharePoint.Lists`; register the trusted publisher:
   nuget.org → account → Trusted publishing → add GitHub as publisher with
   repository `TheJamLabs/JamLabs.SharePoint.Lists`, workflow `publish.yml`,
   environment `nuget-publish`.
2. **GitHub repository:** Settings → Environments → New environment
   `nuget-publish`; optionally add required reviewers and/or a wait timer.
3. **GitHub repository:** Settings → Secrets and variables → Actions →
   Variables → new repository variable `NUGET_PUBLISH_ENABLED` = `true`
   (optionally `NUGET_USERNAME` if the nuget.org owner differs from
   `TheJamLabs`). No secret is required for the OIDC default.
4. **First publish:** merge to `main`, then tag and push:
   `git tag v1.0.0 && git push origin v1.0.0`. The publish workflow runs on
   the tag; watch it in the Actions tab (environment approval may be
   required at step 2).
5. **Verify:** `https://www.nuget.org/packages/JamLabs.SharePoint.Lists/`
   shows the new version.

Deactivating is the reverse: set `NUGET_PUBLISH_ENABLED` back to `false`
(or delete the variable). Merging this ADR's PR alone publishes nothing.

## Alternatives considered

- **API-key secret as the default:** rejected as default — a long-lived
  credential stored in the repository is a standing exfiltration target and
  must rotate; trusted publishing issues short-lived, scoped keys per run.
  Kept as the documented fallback above.
- **Publish on every `main` push / branch:** rejected — prerelease churn and
  accidental publishes; tags give an explicit, auditable release act.
- **Azure DevOps release pipeline instead of GitHub Actions:** rejected —
  GitHub Actions already owns CI, CAR assurance and OIDC trusted publishing
  integration; adding a third publishing surface duplicates the dual-CI
  keep-in-sync burden of ADR-0006 for no gain.
- **Activate immediately behind a manual-only trigger:** rejected — the user
  directive was explicit: prepare, do not activate. The variable gate keeps
  even tag pushes inert until enabled.

## Consequences

- The repository carries a publish workflow that does nothing until a human
  performs the activation checklist; the inert state is the reviewed, merged
  state.
- `Directory.Build.props` now derives package versions from `v*` tags; local
  packs produce `0.1.0-dev` unless a version is supplied explicitly.
- On activation, the `id-token: write` permission and the `nuget-publish`
  environment become load-bearing; removing either silently disables
  publishing (fails closed, not open).
- Published versions are immutable on nuget.org; a bad release cannot be
  unpublished, only superseded (and nuget.org unlisting is slow). The
  in-pipeline test + audit + secret checks exist to make a bad push unlikely.

## Amendment rule

Changing the trigger, the auth method (including switching to the
`NUGET_API_KEY` fallback), the gating gates, or the versioning/tagging
convention lands in this ADR first, then in
`.github/workflows/publish.yml` / `Directory.Build.props`. Activation itself
is not an amendment — it is the checklist above being executed; record the
activation in the tracking issue, not here.