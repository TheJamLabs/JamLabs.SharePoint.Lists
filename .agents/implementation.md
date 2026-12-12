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

Commit: b94eabf (branch standards-gap-closure).