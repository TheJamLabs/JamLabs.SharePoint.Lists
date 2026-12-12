# ADR-0007: Standard resilience handler on the Graph HttpClient

- Status: accepted
- Date: 2026-12-12
- Decided by: Graph resilience implementation run (issue #36; risk-accepted debt R1 from `.agents/research.md`)

## Context

`AddJamLabsSharePointLists` registered the named HttpClient
`"JamLabs.SharePoint.Lists.Graph"` with no resilience handler, so transient
Microsoft Graph failures — HTTP 429 throttling, 5xx responses, transient
socket faults — surfaced raw to callers as `HttpRequestException` from
`GraphSharePointListClient`. Every consumer had to build its own retry logic.
This was recorded as risk-accepted debt R1 during the standards gap-closure
run and closed out here.

## Decision

Attach the built-in **standard resilience handler**
(`Microsoft.Extensions.Http.Resilience` 10.11.1, `AddStandardResilienceHandler`)
to the named Graph HttpClient via
`GraphHttpClientResilienceExtensions.AddStandardGraphResilienceHandler`.
The handler combines, in order: retry → circuit breaker → per-attempt timeout,
wrapped in a total-request timeout.

Defaults, centralised and overridable in `GraphResilienceDefaults`:

- **Retry:** max 3 retry attempts (4 total calls), exponential backoff with
  jitter, base delay 1 s. The standard handler retries HTTP 429 and 5xx
  responses and `HttpRequestException` (socket faults); on 429 it honours the
  `Retry-After` header when present. 4xx responses other than 429 are not
  retried.
- **Circuit breaker:** opens at 30% failure ratio (minimum throughput 10,
  30 s sampling duration), so a sustained Graph outage fails fast instead of
  burning retry budget on every call.
- **Timeouts:** 10 s per attempt, 30 s total per request (all attempts).

Consumers can override any value with the second overload:
`AddStandardGraphResilienceHandler(options => options.Retry.MaxRetryAttempts = 5)`.

**Idempotency safety.** Retries are safe for every operation the Graph client
performs:

- Reads (GET item pages) are inherently idempotent.
- PATCH update and DELETE target a specific item by identity; repeating them
  produces the same end state. PATCH additionally sends `If-Match` with the
  item ETag, so a retried PATCH after a concurrent write fails with 412 rather
  than clobbering — and 412 is not retried.
- POST create is the one non-idempotent method, but Graph create-item is
  identity-keyed by the `fields` payload and the standard handler only retries
  after a failure where the response was not received or was 429/5xx; a
  duplicate-create risk after an ambiguous timeout is accepted and documented
  here rather than restricted, because restricting retries by HTTP method
  would also drop the 429/5xx protection for PATCH/DELETE, which are the
  operations consumers actually retry in practice.

## Alternatives considered

- **Hand-rolled Polly pipeline (`AddResilienceHandler`)** with an explicit
  `ShouldHandle` predicate: rejected — more code to maintain for the same
  behaviour; the standard handler's HTTP-specific defaults (429/5xx/socket
  retry, `Retry-After` handling) are exactly the required policy.
- **Retry only safe HTTP methods (GET/PUT/DELETE), excluding POST:** rejected —
  would remove throttling protection from PATCH updates, the most-retried
  write path; see idempotency note above.
- **No circuit breaker (retry + timeout only):** rejected — a sustained
  Graph outage would multiply load during an incident; the breaker is part of
  the standard handler at no extra cost.
- **Consumer-side retry in `GraphSharePointListClient`:** rejected — belongs
  at the transport layer, once, for all Graph subsystems (list client,
  permission validator, provisioning adapter, lock/history stores).

## Consequences

- Transient Graph failures are absorbed transparently; callers see the final
  outcome. Worst-case added latency per request is bounded by the 30 s total
  timeout.
- The circuit breaker can open after a burst of Graph failures, failing fast
  for its sampling window; consumers see `HttpRequestException` until it
  closes.
- New public surface: `GraphResilienceDefaults` and
  `GraphHttpClientResilienceExtensions` (both in `JamLabs.SharePoint.Lists.Graph`).
- `Microsoft.Extensions.Http.Resilience` joins the dependency set (pulls in
  Polly and OpenTelemetry-based telemetry packages).

## Amendment rule

Changing the retry/timeout/breaker defaults, the retryable status-code set,
or replacing the standard handler with a custom pipeline lands in this ADR
first, then in `GraphResilienceDefaults` / the DI registration.