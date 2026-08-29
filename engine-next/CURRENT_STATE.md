# Engine Next Current State

Updated: 2026-08-29

Status: Phases 0 and 1 complete; Phase 2 in progress

This is the short mutable handoff for the successor engine. Read
[`NORTH_STAR.md`](NORTH_STAR.md) first for cross-cutting invariants, then use its
document map to load only the details relevant to the task.

## Implemented

- isolated four-crate Rust workspace with safe-Rust, dependency, native, and
  Wasm checks;
- core semantic value, identity, address, reference, settings, and epoch
  algebra;
- immutable canonical/calculated workbook versions with sealed prepare/publish
  ownership;
- typed sheet lifecycle, sparse typed-literal, formula, clear-cell, recalculation,
  and ordered batch commands;
- canonical occurrence-preserving formula IR with deterministic on-demand text;
- scalar arithmetic and direct-cell references with relative/absolute axes,
  exposed through one active reference-kernel validation/resolution/evaluation
  path;
- explicit sheet-name resolution to stable identity or durable broken targets;
- direct-cell defined names with stable explicit binding and live contextual
  worksheet-first lookup;
- zero-argument `RAND` with versioned lazy occurrence-keyed generation, no
  global discovery or allocation pass, epoch-seed reproducibility,
  deterministic text, and exact retained restoration;
- full dependency rebuilding, exact precedent/dependent queries, deterministic
  topological evaluation, and non-recursive SCC cycle handling;
- matching sparse scalar and array-capable calculation snapshots, deterministic
  atomic spill footprints, incumbent spill claims, and coarse per-worksheet
  copy-on-write ownership for retained-version isolation;
- ordinary owned immutable formula values with placement-specific rebuild
  bindings;
- deterministic change coalescing and retained-version immutability;
- independent eager oracle coverage for implemented command and reference
  verticals;
- normalized whole-row insertion with direct draft transformation of sparse
  cells, direct-cell formulas and names, retained spill claims, ordered batches,
  and independent seeded oracle coverage;
- normalized whole-row deletion with permanent deleted-cell formula and
  defined-name markers, direct draft transformation, retained spill-claim
  policies, ordered batches, exact restoration, and independent seeded oracle
  coverage;
- normalized whole-column insertion with direct draft transformation of sparse
  cells, direct-cell formulas and names, retained spill claims, ordered batches,
  exact restoration, and independent seeded oracle coverage;
- normalized whole-column deletion with permanent deleted-cell formula and
  defined-name markers, direct draft transformation, retained spill-claim
  policies, ordered batches, exact restoration, and independent seeded oracle
  coverage;
- normalized bounded downward cell insertion with lane-aware sparse-cell,
  formula, direct-name, and retained spill-claim projection, ordered batches,
  exact restoration, and independent seeded oracle coverage;
- normalized bounded rightward cell insertion with the corresponding row-lane
  sparse-cell, formula, direct-name, and retained spill-claim projection,
  ordered batches, exact restoration, and independent seeded oracle coverage;
- normalized bounded upward cell deletion with permanent deleted-cell formula
  and defined-name markers, column-lane sparse-cell projection, anchor-owned
  spill removal, partial-footprint rejection, ordered batches, exact
  restoration, and independent seeded oracle coverage;
- normalized bounded leftward cell deletion with the corresponding row-lane
  sparse-cell, formula, direct-name, and retained spill-claim projection,
  permanent deleted-cell targets, ordered batches, exact restoration, and
  independent seeded oracle coverage;
- normalized same- and cross-sheet rectangular range move with before-state
  overlap, full canonical destination overwrite, source-following and
  destination-invalidating formula/name targets, contextual-name freezing,
  Excel-compatible anchor-owned spill handling, ordered batches, exact
  restoration, and independent seeded oracle coverage;
- normalized same- and cross-sheet rectangular range copy with source-retaining
  before-state overlap, full canonical destination overwrite, placement-rebased
  copied formulas, fixed external targets, Excel-compatible spill handling,
  automatic local-name cloning, explicit use-destination or rename-copied
  conflict branches, ordered batches, exact restoration, and independent seeded
  oracle coverage;
- semantic-only canonical formula cells and commands, with deterministic text
  derived lazily from each exact workbook snapshot.

## Phase 2 Status

In progress:

- whole-row and whole-column insertion and deletion are complete for every
  currently implemented positional participant;
- bounded downward and rightward cell insertion are complete;
- bounded upward and leftward cell deletion are complete;
- range move and range copy are complete;
- the Phase 2 implementation surface is complete pending its exit review.

## Phase 1 Status

Complete:

- canonical workbook and immutable version types;
- sheet, cell, formula, direct-cell defined-name, and batch command verticals;
- deterministic on-demand formula printing for the implemented semantic subset;
- full rebuild/recalculation and non-recursive cycle handling;
- sealed preparation/publication and stale-transaction rejection;
- exact runtime-local retained-version restoration with matching calculation
  snapshots, deterministic change sets, ABA-safe publication revisions, and
  allocator high-water preservation;
- retained old-version isolation;
- scoped-name placement, shadowing, and explicit non-rebinding contracts;
- volatile random calculation reproducible from the recorded epoch;
- array anchor results, visible spill cells, incumbent-first blocker and overlap
  handling, footprint and claim-order change reporting, accepted canonical
  spill-child writes, snapshot-seeded candidate preparation, deterministic
  empty-seed initialization, and exact claim-order restoration;
- equivalent formula meaning with placement and edit isolation plus
  independent-oracle coverage;
- seeded and focused differential oracle coverage.

The active Phase 1 formula subset deliberately remains scalar-producing. Spill
projection contracts use precomputed array results at the calculation-snapshot
boundary; array-producing functions and spill-aware dependency aliases belong
to later formula verticals.

The Phase 1 exit review passed on 2026-08-27 after independently assessing every
delivery-plan criterion. The review added differential coverage for exact
semantic dependency queries, rejected recursively nested batch commands through
a stack-safe typed boundary, corrected array-conflict planning when desired
footprints cover canonical formula anchors, and made the eager oracle continue
acyclic evaluation downstream of cyclic SCCs. Two consecutive fresh assessments
were clear and the complete verification entrypoint passed.

Functions and ranges remain broadly unimplemented; most of that surface belongs
to Phase 3. The completed `RAND` vertical supplies the Phase 1 proof of volatile
epoch reproducibility; time-based volatile functions remain deferred pending the
explicit time-zone contract.

The standalone stable cell-slot anchor spike now matches the accepted
positional engine across 384 deterministic sequential direct-cell steps covering
every implemented structural command class, plus a focused invalid-relative
copy/recovery case. The comparison checks canonical content, formula encoding
and text, precedents, dependents, formula count, and command outcomes after each
step. This is positive evidence for stable point anchors; range identity and
partial-overlap semantics were the decisive next representation question.

The rectangular-range slice now passes six focused Excel-derived contracts and
512 generated structural steps against an independent eager-coordinate oracle.
A range of any area uses one typed normalized range anchor plus per-instance
endpoint orientation and axis modes. Excel 16.111.3 confirmed that complete
source containment moves the range, complete destination containment deletes
it, and partial source or destination overlap leaves it unchanged. This avoids
per-cell expansion and supports a provisional hybrid of stable point-slot and
stable rectangular-range anchors.

## Recommended Next Work

1. Turn the provisional point-plus-rectangle hybrid in the
   [stable cell-slot anchor spike](docs/spikes/stable-cell-slot-anchors.md) into
   an explicit decision record and bounded production migration plan, including
   spatial/interval indexes, cross-sheet range qualification, retained-version
   storage, and fallback policy for future non-rectangular reference forms.
2. Run the Phase 2 exit review against every delivery-plan criterion, resolve
   any findings, and record whether the structural-compiler phase is complete.

## Verification

The latest complete `./scripts/check.sh` run passes formatting, dependency and
architecture audits, native and Wasm compilation, Clippy with warnings denied,
tests, documentation tests, and warning-denied documentation generation.

The source-size report emits informational review notices for cohesive modules.
They are not check failures.

## Known Deferred Engineering Issues

See [`DEFERRED_ISSUES.md`](DEFERRED_ISSUES.md) for accepted unresolved findings.
They must be revisited before accepting untrusted formula input or exposing the
affected behavior through a production host boundary.
