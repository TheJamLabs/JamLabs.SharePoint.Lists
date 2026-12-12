# ADR-0004: GPL-3.0-or-later licensing

- Status: accepted
- Date: 2026-12-12
- Decided by: onboarding run (recorded by implementation run); license pre-dates this ADR

## Context

The framework is distributed as a NuGet package. `LICENSE` and
`Directory.Build.props` (`PackageLicenseExpression`) declare
GPL-3.0-or-later from the first commit.

## Decision

The framework is licensed GPL-3.0-or-later. No other license is offered,
including a commercial dual license.

## Alternatives considered

- MIT/Apache-2.0: rejected by the project owner — copyleft is deliberate
  so derivatives stay open.
- Dual licensing: rejected — no commercial licensing motion exists.

## Consequences

- Consumers must comply with GPL-3.0 (source availability of derivatives).
- License expression must stay in sync between `LICENSE` and
  `Directory.Build.props`.

## Amendment rule

The implementation run must amend this ADR rather than silently deviate:
any license change is a project-owner decision recorded here (and in
`LICENSE` + `Directory.Build.props`) before it ships.