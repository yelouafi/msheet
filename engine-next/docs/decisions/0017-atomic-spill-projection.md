# Decision 0017: Atomic Spill Projection

Date: 2026-08-27

Status: superseded by [Decision 0019](0019-incumbent-spill-claims.md)

## Context

Phase 1 requires array-capable calculation snapshots and a dynamic-array
foundation before the broader formula surface produces arrays. The architecture
already fixes one formula anchor, one calculated array value, one derived
footprint, and atomic publication, but it did not define projection failure or
the result of two arrays claiming the same otherwise-empty address.

Choosing a winner from evaluation order would make a published answer depend on
scheduling policy. Retrying projections until one wins would retain the same
hidden priority while adding a convergence protocol to the correctness oracle.

## Decision

- Full recalculation first produces a complete map of calculated anchor results.
  Spill projection is a separate deterministic snapshot-construction phase.
- A successful array retains its `ArrayValue` at the formula anchor and derives
  one rectangular footprint containing the anchor and every visible scalar
  element. A one-cell array owns a one-cell footprint.
- A footprint is invalid when its dimensions cannot fit the coordinate domain or
  when any non-anchor address contains ordinary canonical cell content.
- Desired array footprints are planned before any is installed. If two or more
  desired footprints claim the same address, every involved array is blocked.
  No calculation or address ordering selects a winner.
- A blocked array publishes scalar `#SPILL!` at its anchor and publishes neither
  a spill footprint nor derived children.
- Cell mutation commands reject a target that is a child in the captured
  published footprint. Mutating the anchor is allowed and releases that
  footprint's protection for later commands in the same ordered batch.
- Spill footprints remain calculated state. Canonical workbook storage never
  materializes spill children.

## Consequences

- Spill answers are reproducible across different valid evaluation schedules
  and future parallel implementations.
- Publication never exposes a partial footprint. Visible values, ownership,
  change reporting, and write protection all describe one exact snapshot.
- A scalar and a one-cell array with the same visible value remain
  distinguishable through the array anchor and footprint query.
- The initial formula evaluator can remain scalar-only. Focused tests inject
  precomputed array results at the projection boundary; array-producing
  functions and spill-aware dependency aliases remain later formula verticals.
- The all-conflicting-arrays-fail rule is explicit msheet semantics. Any future
  compatibility evidence requiring a priority winner needs a replacement
  decision and semantic-contract review.

## Rejected Alternatives

### First calculated anchor wins

Rejected because scheduling and storage order would become observable formula
semantics and constrain later parallel or incremental calculation.

### Last calculated anchor wins

Rejected for the same reason and because it would require removing an already
projected immutable result during snapshot construction.

### Publish the array value without a footprint

Rejected because readers and commands would observe different versions of the
same result and would need lazy repair or hidden projection policy.
