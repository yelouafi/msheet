# Archived Engine Next Decision Index

Status: historical, non-normative, immutable

Decision records explain why settled choices were made. They are historical
evidence, not a second copy of the live specification. Current normative
contracts belong to [`../../NORTH_STAR.md`](../../NORTH_STAR.md) and the routed
architecture detail documents.

Use [`../slices.md`](../slices.md) for the concise delivery chronology. Consult
an individual record only when deeper rationale, compatibility evidence, or
rejected alternatives are relevant. Never derive current implementation
requirements from this archive.

The records below are retained unchanged. Their supersession links describe
history only; the normative documents already contain the consolidated final
state.

## Records

- [`0001`](0001-canonical-formula-ir-boundary.md): canonical formula IR boundary;
  formula-entry terminology and behavior later refined by 0012.
- [`0002`](0002-rust-kernel-and-wasm-boundary.md): Rust semantic kernel and Wasm
  boundary.
- [`0003`](0003-unresolved-formula-symbol-ownership.md): unresolved formula
  symbol ownership; superseded by 0011 and 0012.
- [`0004`](0004-initial-formula-presentation-preservation.md): superseded initial
  formula-presentation preservation scope.
- [`0005`](0005-generic-formula-ast-occurrence-model.md): generic occurrence AST;
  formula type-state terminology later refined by 0012.
- [`0006`](0006-prepared-formula-binding-overlay.md): prepared formula binding
  overlay; superseded by 0011.
- [`0007`](0007-sheet-lifecycle-command-vertical.md): sheet lifecycle command
  vertical.
- [`0008`](0008-sparse-typed-literal-cell-vertical.md): sparse typed-literal cell
  vertical.
- [`0009`](0009-reference-free-canonical-formula-vertical.md): reference-free
  canonical formula vertical; command boundary later refined by 0012.
- [`0010`](0010-direct-cell-reference-dependency-vertical.md): direct-cell
  dependency vertical; sheet behavior refined by 0012 and reference scope
  extended by 0013.
- [`0011`](0011-minimal-reference-rebuild-state.md): minimal retained reference
  rebuild state.
- [`0012`](0012-sheet-name-resolution-and-lifecycle.md): sheet-name resolution and
  lifecycle.
- [`0013`](0013-defined-name-lifecycle-and-contextual-resolution.md): defined-name
  lifecycle and contextual resolution.
- [`0014`](0014-exact-retained-version-restoration.md): exact retained-version
  restoration with ABA-safe runtime publication revisions.
- [`0015`](0015-deterministic-rand-vertical.md): deterministic `RAND` stream,
  original allocation order, formula vertical, and independent oracle; global
  allocation superseded by 0016.
- [`0016`](0016-occurrence-keyed-randomness.md): lazy occurrence-keyed random
  generation without a global discovery or allocation pass.
- [`0017`](0017-atomic-spill-projection.md): superseded order-independent
  dynamic-array spill projection and child write protection.
- [`0018`](0018-reject-nested-batches.md): reject nested batches at the command
  boundary and dismantle rejected command trees iteratively.
- [`0019`](0019-incumbent-spill-claims.md): Excel-compatible incumbent spill
  claims and canonical writes into spill children.
- [`0020`](0020-whole-row-insertion-vertical.md): normalized whole-row insertion,
  before-state planning, formula/name transformation, and spill preflight;
  invalid-relative-reference handling superseded by 0031.
- [`0021`](0021-semantic-only-formulas-and-on-demand-printing.md): semantic-only
  canonical formula cells and deterministic on-demand formula text.
- [`0022`](0022-whole-row-deletion-and-deleted-cell-tombstones.md): normalized
  whole-row deletion, payload-free permanent deleted-cell markers, defined-name
  target invalidation, and spill-claim policy; invalid-relative-reference
  handling superseded by 0031.
- [`0023`](0023-whole-column-insertion-vertical.md): normalized whole-column
  insertion using the settled before-state planner, formula/name transformation,
  and column-oriented spill preflight; invalid-relative-reference handling
  superseded by 0031.
- [`0024`](0024-whole-column-deletion-vertical.md): normalized whole-column
  deletion using the permanent deleted-cell contract, before-state planning,
  and column-oriented spill ownership policy.
- [`0025`](0025-bounded-insert-cells-down-vertical.md): normalized bounded
  downward cell insertion, lane-aware formula/name transformation, and atomic
  spill-footprint policy; invalid-relative-reference handling superseded by
  0031.
- [`0026`](0026-bounded-insert-cells-right-vertical.md): normalized bounded
  rightward cell insertion, row-lane-aware formula/name transformation, and
  atomic spill-footprint policy; invalid-relative-reference handling superseded
  by 0031.
- [`0027`](0027-bounded-delete-cells-up-vertical.md): normalized bounded upward
  cell deletion, permanent deleted-cell targets, and anchor-owned spill removal
  with partial-footprint rejection.
- [`0028`](0028-bounded-delete-cells-left-vertical.md): normalized bounded
  leftward cell deletion, permanent deleted-cell targets, and the corresponding
  row-lane spill ownership policy.
- [`0029`](0029-range-move-vertical.md): same- or cross-sheet rectangular range
  move with before-state overlap semantics, source-following and
  destination-invalidating targets, and Excel-compatible anchor-owned spill
  handling.
- [`0030`](0030-range-copy-vertical.md): source-retaining rectangular range copy,
  placement-rebased formulas, fixed external targets, Excel-compatible spill
  ownership, and explicit worksheet-local-name conflict resolution.
- [`0031`](0031-v1-invalid-cell-reference-markers.md): V1 durable invalid-cell
  markers, raw-invalid versus copied-marker behavior, and complete structural-
  command and future native-serialization policy.

## Foundational Decisions Without Dedicated Records

The following cross-cutting choices are retained directly in the master and
their owning details:

- the successor remains isolated under `engine-next` until explicit cutover;
- the initial kernel is headless;
- msheet semantics are versioned rather than delegated to a moving external
  application;
- canonical workbook state and calculated snapshots are distinct but publish
  atomically;
- stable identity is selective and cells remain positional;
- the full rebuild is the correctness oracle before optimization;
- persistence is a host effect;
- the initial workspace has four ownership-enforcing crates.
