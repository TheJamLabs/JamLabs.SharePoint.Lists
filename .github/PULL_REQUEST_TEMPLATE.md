## What this PR changes

<!-- One paragraph: what and why. -->

## Checklist

- [ ] `dotnet build JamLabs.SharePoint.Lists.sln -c Release` is green
- [ ] `dotnet test JamLabs.SharePoint.Lists.sln -c Release` is green (all tests pass; none removed without discussion)
- [ ] If either pipeline changed, BOTH `.github/workflows/ci.yml` and `.azuredevops/azure-pipelines.yml` were updated in the same PR (keep-in-sync headers, ADR-0006)
- [ ] If a recorded decision changed, the ADR in `docs/adr/` was amended FIRST (amendment rule), not silently deviated from
- [ ] Domain terms used in names/prose match `GLOSSARY.md`
- [ ] No secrets, tokens or client secrets in code, logs or this description

## Issues closed

<!-- Closes #NN -->