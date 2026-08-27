# Decision 0011: Minimal Reference Rebuild State

Date: 2026-08-25

Status: accepted; formula command-input terminology superseded by Decision 0012
and snapshot reproducibility inputs refined by Decision 0019

## Context

The direct-cell-reference vertical initially introduced retained prepared
formula objects containing the canonical formula, a formula placement, runtime
read identity, resolved bindings, and dependencies. That proved the reference
semantics, but duplicated facts already present in the canonical workbook and
kept structures whose only justification was a possible future compiled
evaluator.

The initial engine optimizes for the smallest model that proves correctness.
Future execution representations must be introduced from measured need rather
than anticipated here.

## Decision

- A formula cell is identified during calculation by its ordinary
  `CellAddress`; there is no separate formula-placement type.
- `SetCellFormula` accepts a validated `CanonicalFormula` and optional lossless
  presentation. Parsing and binding an `UnboundFormula` belong to the authoring
  boundary before the workbook command.
- A full calculation rebuild resolves each canonical reference into a temporary
  occurrence-to-target table for that formula address.
- The same temporary table drives dependency-index construction and formula
  evaluation, then is discarded with SCC components and evaluation schedules.
- Publication retains only the canonical workbook, its matching calculation
  snapshot, and the exact dependency index needed by the public precedent and
  dependent query API.
- Canonical state, calculation snapshot, and dependency index are constructed
  from the same private candidate and publish atomically.

There is no retained `PreparedFormula`, `PreparedRuntime`, preparation
environment, per-formula read identity, runtime unresolved-symbol identity, or
prepared-program/cache identity in the initial engine.

## Consequences

- Every published snapshot remains reproducible from its canonical workbook,
  epoch, and captured spill-claim seed. The retained dependency index remains
  independently reproducible from canonical workbook meaning alone.
- Relative and current-sheet references remain address-dependent without
  acquiring another durable identity concept.
- Canonical formula sharing is preserved because rebuild scratch never mutates
  or copies formula meaning into canonical state.
- Adding bytecode, caches, incremental invalidation, or retained binding tables
  requires measurement, an explicit invariant, and a later decision.

This decision supersedes Decision 0003's runtime unresolved-symbol identities,
Decision 0006's retained prepared-formula overlay, and the command-input and
retained-runtime portions of Decisions 0001, 0009, and 0010.
