# ADR-0003: File/Graph/NoOp distributed lock provider trio

- Status: accepted
- Date: 2026-12-12
- Decided by: onboarding run (recorded by implementation run); provider trio pre-dates this ADR

## Context

Schema provisioning and migrations must not run concurrently against the
same SharePoint list scope. The framework defines `IDistributedLockProvider`
and ships exactly three providers: File, Graph and NoOp.

## Decision

The provider trio is the supported set:

- **File** — single-host/process-tree locking; zero infrastructure.
- **Graph** — SharePoint-list-backed lease; works across hosts without extra
  infrastructure, at the cost of Graph API latency and lease-expiry handling.
- **NoOp** — explicit opt-out for single-writer deployments and tests.

No database- or cache-backed provider (Redis, SQL) ships by default.

## Alternatives considered

- Redis/SQL lock provider: rejected for the default set — adds infrastructure
  dependencies a class library should not impose; consumers can implement
  `IDistributedLockProvider` themselves.
- Single provider only: rejected — the deployment topologies in use (single
  host, multi host, tests) each have a genuinely different best provider.

## Consequences

- Consumers pick a provider via DI per deployment topology.
- NoOp must be a conscious choice; it disables mutual exclusion.

## Amendment rule

The implementation run must amend this ADR rather than silently deviate:
adding or removing a shipped provider, or changing lease semantics, lands
here first, then in code.