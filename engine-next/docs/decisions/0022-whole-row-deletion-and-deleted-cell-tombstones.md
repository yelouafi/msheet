# Decision 0022: Whole-Row Deletion and Deleted-Cell Tombstones

Date: 2026-08-28

Status: accepted

## Context

Whole-row deletion is the second Phase 2 structural compiler vertical. Unlike
insertion, deletion can remove a once-valid formula or defined-name target. A
typed permanent state is required because retaining an ordinary positional
reference would allow later content at the same coordinate to repair it
silently. No current calculation, printing, dependency, undo, diagnostic, or
adapter contract requires deletion provenance beyond that permanent state.

The command must also project sparse cells, formula placements and references,
defined-name targets, and retained spill claims from one before-coordinate
space. Ordered batches must continue in the post-deletion coordinate space.

## Decision

- `RowDeletion` is the normalized positional value. It contains a stable
  `SheetId`, zero-based start row, and non-zero `u32` count. Its deleted interval
  is compared in a widened domain so deletion at `u32::MAX` is well-defined.
- A coordinate before the deleted interval or on another sheet is unchanged. A
  coordinate inside the interval is removed. A later coordinate moves up by the
  count.
- `WorkbookCommand::DeleteRows` remains an explicit command and plans every
  currently implemented participant from one immutable before-state.
- A surviving direct-cell formula reference whose valid before-state target is
  removed becomes the payload-free `FormulaReference::DeletedCell` variant.
- A deleted-cell formula occurrence always resolves to `#REF!`, prints as
  `#REF!`, contributes no dependency, never rebinds, and remains unchanged by
  later structural edits.
- Existing invalid relative references and broken sheet references remain their
  existing representations. A structural deletion marker is distinct because
  it records the permanent semantic outcome of one structural command.
- A direct-cell defined name retains its identity, spelling, and scope when its
  target is deleted. Its target becomes the payload-free
  `DefinedNameTarget::DeletedCell`, which resolves as `#REF!` and never rebinds.
  Formula occurrences still print the defined name rather than expanding its
  target.
- Formulas and canonical literals whose containing cells lie inside the deleted
  interval are removed. Surviving formulas and targets transform independently
  and relative axes are re-encoded from the transformed formula placement.
- A retained spill claim whose anchor is deleted is discarded. Complete claims
  after the interval move up. Deleting only through children of a surviving
  claim is rejected as an indivisible-owner conflict.
- Defined-name target changes are explicit change-set entries even when the
  definition's identity, spelling, and scope remain unchanged.
- Later commands in an ordered batch observe the post-deletion coordinate
  space. Preparation still performs one calculation, validation, change-set
  derivation, and publication for the complete batch.

## Consequences

- Coordinate reuse cannot resurrect a formula or defined-name reference whose
  target was deleted.
- Formula IR and defined-name state retain only the permanent semantic outcome;
  lossless deletion provenance would require a separate future contract.
- Exact undo continues to restore retained versions; tombstones are not inverse
  commands or an undo mechanism.
- Formula and defined-name target representations now distinguish a missing
  symbol, an invalid coordinate, a broken sheet, and a structurally deleted
  once-valid cell where those distinctions affect durable meaning.
- The independent eager oracle implements deletion and tombstone creation
  without calling production structural or formula services.

## Rejected Alternatives

### Retain the former reference encoding and last resolved address

Rejected because no current semantic consumer reads that information, undo
restores exact retained versions without it, and retaining speculative
provenance would enlarge canonical state and structural transformation policy.

### Keep the ordinary positional reference and mark it invalid elsewhere

Rejected because validity could drift from the reference, callers would need to
coordinate parallel state, and later coordinate reuse could accidentally heal
the reference.

### Wrap every current reference in a `Live` variant

Rejected because the existing `FormulaReference::Cell` and direct
`CellAddress` target already represent current targets. Adding only the deleted
variant keeps the common representation and APIs shallower.
