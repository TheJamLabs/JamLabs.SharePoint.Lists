# Implementation — standards gap-closure run

Run: implementation (coder via lead) for milestone "Standards gap closure" (#1).
Branch: `standards-gap-closure`. Contract: `.agents/requirements.md` (T1.1–T7.3).
Baseline verified before changes: `dotnet build -c Release` 0 errors;
`dotnet test -c Release` 51/51 passed.

## Work-list status

| ID | Item | Status | Files touched | Validation |
|----|------|--------|---------------|------------|
| T2.1 | GitHub ci.yml mirroring ADO | done | `.github/workflows/ci.yml` (new) | YAML mirrors ADO steps; command-level checks below |
| T2.2 | Vulnerable-package step in ci.yml | done | `.github/workflows/ci.yml` | `dotnet list package --vulnerable --include-transitive --project src/...csproj` → exit 0, no vulnerable packages |
| T2.3 | Vulnerable step + sync headers (both pipelines) | done | `.azuredevops/azure-pipelines.yml`, `.github/workflows/ci.yml` | audit step added before Pack; "KEEP IN SYNC" header in both files |
| T3.4 | ADO sync-header cross-reference | done | `.azuredevops/azure-pipelines.yml` | header present (delivered with T2.3) |
| T1.1 | Vendor CAR kit (enable.py --apply) | done | `scripts/car/{car-scan.py,verifier.py,car.schema.v0.1.json}`, `.github/workflows/assurance-daily.yml` | `enable.py --check --repo .` → enabled: YES; car-scan.py --help works; schema JSON valid |
| T1.2 | CAR schedule + commit-back verified | done | `.github/workflows/assurance-daily.yml` (as installed) | cron `4 4 * * *` daily; scan→verify→commit-back steps present in file |
| T1.3 | CAR permissions verified | done | `.github/workflows/assurance-daily.yml` | `permissions: contents: write` (+ id-token: write) read directly from the installed file — not assumed |
| T6.1 | Fix Directory.Build.props URLs | done | `Directory.Build.props` | both URLs now TheJamLabs org; no stale Dostoy1024 refs outside .agents artifacts |
| T6.2 | Verify dotnet pack metadata | done | — | `dotnet pack` → nuspec projectUrl correct, license GPL-3.0-or-later; note: RepositoryUrl is MSBuild-only, does not flow to nuspec |

Commits on `standards-gap-closure`: b94eabf (CI), next (CAR), 4438c97 (metadata).
