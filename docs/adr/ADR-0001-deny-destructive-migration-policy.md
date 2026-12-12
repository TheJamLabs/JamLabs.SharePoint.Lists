# ADR-0001: Deny-destructive migration approval policy as default

- Status: accepted
- Date: 2026-12-12
- Decided by: onboarding run (recorded by implementation run); policy pre-dates this ADR

## Context

Schema migrations against SharePoint lists can delete columns, lists and
data irreversibly. The framework ships
`DenyDestructiveMigrationApprovalPolicy`, which rejects destructive schema
diff entries unless an explicit approval is supplied. This decision was made
in the framework's design but was never recorded as an ADR.

## Decision

The deny-destructive approval policy is the default migration approval
policy. Destructive schema-diff entries (column/list deletion, data-losing
type changes) are blocked unless the caller supplies an approval
(`IMigrationApprovalPolicy` implementation that permits them).

## Alternatives considered

- Allow-destructive-by-default: rejected — an accidental destructive diff
  would silently delete production list data.
- No policy hook at all: rejected — legitimate destructive migrations
  (decommissioning) must remain possible via explicit approval.

## Consequences

- Destructive migrations require a deliberate opt-in per execution.
- Consumers can swap the policy via DI, but the safe default ships.

## Amendment rule

The implementation run must amend this ADR rather than silently deviate:
any change to the default policy or its approval semantics lands here first
(new status/superseding ADR or an amendment note), then in code.