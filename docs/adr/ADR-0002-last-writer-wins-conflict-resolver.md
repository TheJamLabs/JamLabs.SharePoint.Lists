# ADR-0002: Last-writer-wins as default conflict resolver

- Status: accepted
- Date: 2026-12-12
- Decided by: onboarding run (recorded by implementation run); resolver pre-dates this ADR

## Context

`SharePointSyncEngine` performs a bidirectional diff of two `ISyncEndpoint<T>`
sets and must decide what happens when both sides changed the same item. The
framework ships `LastWriterWinsConflictResolver` as the default.

## Decision

Last-writer-wins (by modification timestamp) is the default conflict
resolver. The conflict bucket is resolved by taking the most recently
modified item and mirroring it to the other endpoint.

## Alternatives considered

- Merge-based resolution: rejected for the default — field-level merge
  semantics for SharePoint columns are ambiguous and error-prone.
- Fail-on-conflict: rejected — makes the sync engine unusable for its
  primary mirror use case out of the box.
- Custom resolver by default: rejected — no single policy fits all
  consumers; keep it pluggable instead.

## Consequences

- Conflicts resolve deterministically without operator input.
- Consumers needing merge or manual-review semantics supply their own
  `IConflictResolver` via DI.

## Amendment rule

The implementation run must amend this ADR rather than silently deviate:
a change to the default resolution semantics lands here first, then in code.