# Decision 0031: V1 Invalid-Cell Reference Markers

Date: 2026-08-29

Status: accepted; supersedes only the invalid-relative-reference provisions of
Decisions 0020, 0022, 0023, 0025, and 0026 and clarifies Decisions 0024 and
0027–0030

## Context and Evidence

A direct-cell reference with a relative axis can resolve outside the coordinate
domain at one formula placement. That is a placement-dependent invalid encoding,
not yet a durable structural outcome. If a structural command relocates the
formula owner while retaining the same encoding, the reference can accidentally
become valid. For example, a row offset of `-1` is invalid from row zero but
would resolve to row zero after the formula moves to row one.

The Phase 2 structural implementation therefore needs a durable state that
preserves the old invalid meaning when relocation is required to preserve
meaning. The existing `DeletedCell` state is not suitable: it means that a
once-valid target was removed or invalidated by a structural command. Broken
sheet references and unresolved names also have different causes and binding
contracts.

The implemented transformation and independent-oracle fixtures cover owner
relocation through whole-row, whole-column, bounded-lane, and range-move
commands. Range copy supplies contrary evidence for a blanket materialization
rule: copy deliberately preserves relative encoding so that it rebases from the
new placement, and an invalid source-relative encoding may consequently become
valid in the copy. A previously materialized durable marker must not heal under
that same copy.

`FormulaIrVersion::V1` is the only stored-formula version. No supported native
`engine-next` serialization schema or migration path has shipped, and native
`.msheet` migration remains a future host/adapter milestone. The complete V1
contract can therefore include the marker before a persisted V1 encoding exists.

## Decision

- `FormulaReference::InvalidCell` is a payload-free durable V1 stored-formula
  state. It means that a direct-cell reference was already invalid in the
  before-state and its formula owner was structurally relocated under
  meaning-preserving edit semantics.
- A raw placement-invalid reference remains
  `FormulaReference::Cell(FormulaCellReference)`. Its relative encoding and axis
  modes are still meaningful and may resolve differently when formula-copy
  semantics intentionally rebase it.
- `InvalidCell` always resolves and prints as `#REF!`, contributes no dependency,
  remains unchanged by every later structural command, and never becomes a raw
  cell reference again.
- `InvalidCell` is distinct from `DeletedCell`. `DeletedCell` records a once-valid
  target removed or invalidated by deletion or destination overwrite;
  `InvalidCell` preserves an already-invalid target across owner relocation.
  Both are distinct from a broken sheet identity and an unresolved defined-name
  lookup.
- For `InsertRows`, `InsertColumns`, `InsertCellsDown`, and `InsertCellsRight`, a
  raw invalid reference is retained when the formula owner stays fixed and
  materialized as `InvalidCell` when the owner moves. Existing durable markers
  remain unchanged.
- For `DeleteRows`, `DeleteColumns`, `DeleteCellsUp`, and `DeleteCellsLeft`, a
  formula removed by the command leaves canonical state. In each surviving
  formula, a raw invalid reference is retained when the owner stays fixed and
  materialized as `InvalidCell` when the owner moves. A valid target removed by
  the command becomes `DeletedCell`; existing durable markers remain unchanged.
- For `MoveRange`, the same relocation rule applies to every surviving formula:
  a raw invalid reference materializes as `InvalidCell` only when its owner
  moves. Valid source targets follow, valid destination-only targets become
  `DeletedCell`, and existing durable markers remain unchanged.
- For `CopyRange`, raw `Cell` encoding is copied unchanged even when it is
  invalid at the source placement. Relative axes rebase at the copied placement
  and may become valid there. Existing `InvalidCell` and `DeletedCell` markers
  are copied unchanged and remain invalid. Copy does not inspect source
  resolution to manufacture either marker.
- `FormulaIrVersion::V1` includes `InvalidCell`; this decision does not introduce
  V2. Because no supported native formula-IR serialization predates this
  decision, no persisted payload migration exists or is added. Retained in-memory
  versions remain exact and need no rewriting.
- The future native schema must encode raw `Cell`, `InvalidCell`, and
  `DeletedCell` as distinct V1 states and validate them on load. It must not
  collapse either marker into an arbitrary relative offset or infer one marker
  from the other. Any future change to these meanings or inability to represent
  them losslessly requires an explicit formula-IR version and migration
  decision.

All other provisions of Decisions 0020 and 0022–0030 remain accepted.

## Consequences

- Meaning-preserving structural relocation cannot accidentally repair an
  already-invalid relative reference.
- Copy retains ordinary spreadsheet relative-rebase behavior without weakening
  the permanence of a materialized invalid marker.
- V1 has a complete representational contract before native persistence is
  implemented; this decision adds no serializer, adapter, or speculative
  migration code.
- Diagnostics may distinguish invalid-before-relocation from deletion, broken
  sheet resolution, and unresolved name lookup even though calculation and
  deterministic printing currently expose `#REF!` for the cell-marker cases.

## Rejected Alternatives

### Keep the raw relative encoding through every owner relocation

Rejected because the same offset may become valid at the new placement and
silently change a `#REF!` result into a live dependency.

### Convert every currently invalid relative reference immediately

Rejected because raw invalidity is placement-dependent. A normal formula copy
must preserve its relative encoding and may validly rebase it into the
coordinate domain.

### Reuse `DeletedCell`

Rejected because it would erase the difference between a reference that was
already invalid and a once-valid target removed by a structural command. Those
states have different command policies and diagnostic meaning.

### Introduce `FormulaIrVersion::V2` now

Rejected because there is no supported persisted V1 representation to migrate,
and the marker completes rather than revises the pre-persistence V1 contract.
A version bump without a source or target serialization contract would create
an empty migration ceremony.

### Defer the representation until native persistence

Rejected because structural commands already publish this durable semantic
state. Canonical meaning must be settled before an adapter serializes it.
