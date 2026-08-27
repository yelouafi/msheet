# Engine Next Current State

Updated: 2026-08-27

Status: Phase 0 complete; Phase 1 implementation complete, exit review pending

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
- canonical occurrence-preserving formula IR with lossless non-authoritative
  presentation;
- scalar arithmetic and direct-cell references with relative/absolute axes,
  exposed through one active reference-kernel validation/resolution/evaluation
  path;
- explicit sheet-name resolution to stable identity or durable broken targets;
- direct-cell defined names with stable explicit binding and live contextual
  worksheet-first lookup;
- zero-argument `RAND` with versioned lazy occurrence-keyed generation, no
  global discovery or allocation pass, epoch-seed reproducibility, generated
  presentation, and exact retained restoration;
- full dependency rebuilding, exact precedent/dependent queries, deterministic
  topological evaluation, and non-recursive SCC cycle handling;
- matching sparse scalar and array-capable calculation snapshots, deterministic
  atomic spill footprints, spill-child write protection, and limited worksheet
  copy-on-write sharing;
- draft-local structural-equality formula interning with immutable whole-tree
  sharing, cell-owned presentation, and placement-specific rebuild bindings;
- deterministic change coalescing and retained-version immutability;
- independent eager oracle coverage for implemented command and reference
  verticals.

## Phase 1 Status

Complete:

- canonical workbook and immutable version types;
- sheet, cell, formula, direct-cell defined-name, and batch command verticals;
- lossless formula presentation for implemented rewrite categories;
- full rebuild/recalculation and non-recursive cycle handling;
- sealed preparation/publication and stale-transaction rejection;
- exact runtime-local retained-version restoration with matching calculation
  snapshots, deterministic change sets, ABA-safe publication revisions, and
  allocator high-water preservation;
- retained old-version isolation;
- scoped-name placement, shadowing, and explicit non-rebinding contracts;
- volatile random calculation reproducible from the recorded epoch;
- array anchor results, visible spill cells, deterministic blocker and overlap
  handling, footprint change reporting, and batch-aware spill-child protection;
- equivalent whole-formula sharing with focused storage, placement, edit
  isolation, and independent-oracle coverage;
- seeded and focused differential oracle coverage.

The active Phase 1 formula subset deliberately remains scalar-producing. Spill
projection contracts use precomputed array results at the calculation-snapshot
boundary; array-producing functions and spill-aware dependency aliases belong
to later formula verticals.

Phase 1 implementation is complete, but its exit review has not yet assessed
every delivery-plan criterion. Functions and ranges remain broadly unimplemented;
most of that surface belongs to Phase 3. The completed `RAND` vertical supplies
the Phase 1 proof of volatile epoch reproducibility; time-based volatile
functions remain deferred pending the explicit time-zone contract.

## Recommended Closeout Order

1. Phase 1 exit review.

Do not begin Phase 2 structural commands until the Phase 1 exit review either
passes or explicitly amends the delivery plan.

## Verification

The latest complete `./scripts/check.sh` run passes formatting, dependency and
architecture audits, native and Wasm compilation, Clippy with warnings denied,
tests, documentation tests, and warning-denied documentation generation.

The source-size report emits one informational review notice for the cohesive
eager oracle module. It is not a check failure.

## Known Deferred Engineering Issues

See [`DEFERRED_ISSUES.md`](DEFERRED_ISSUES.md) for accepted unresolved findings.
They must be revisited before accepting untrusted formula input or exposing
formula presentation through a production host boundary.
