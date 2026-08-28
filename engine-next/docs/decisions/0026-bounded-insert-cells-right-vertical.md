# Decision 0026: Bounded Insert-Cells-Right Vertical

Date: 2026-08-28

Status: accepted

## Context

Bounded downward cell insertion established the first finite-lane structural
command. The horizontal counterpart must preserve the same fixed-transform and
indivisible-owner contracts while remaining a distinct command with explicit
row-lane geometry.

The current public formula subset contains direct-cell references but no range
IR. This vertical therefore owns exact cell, formula, direct-name, and retained
spill-claim behavior without speculating about future range-reference shapes or
collapsing bounded commands into a generic coordinate shift.

## Decision

- `CellsRightInsertion` is the normalized positional value. It contains a stable
  `SheetId`, zero-based start row, non-zero lane row count, zero-based start
  column, and non-zero rightward shift count.
- The selected rectangle is represented by the start row and row count for its
  height plus the start column and shift count for its width. Row-lane
  membership is compared in a widened integer domain so the interval cannot
  wrap near `u32::MAX`.
- A coordinate on another worksheet, outside the bounded row lane, or left of
  the start column remains fixed. Other coordinates move right by the shift
  count. Mapping an existing positional participant outside the `u32` domain is
  a typed preparation failure.
- `WorkbookCommand::InsertCellsRight` remains an explicit command. It does not
  introduce a generic shift command, an axis flag, or a speculative feature-
  participant registry.
- Each participant transforms its own old value on the disposable private draft
  with the same fixed transform. Any failure discards the complete draft.
- Formula placement and every valid direct-cell target project independently
  through the transform. Absolute and relative axis modes remain unchanged;
  relative axes are re-encoded from the transformed placement. Formulas outside
  the lane still update when they target a moved cell, and a moved formula
  re-encodes a target that stayed outside the lane.
- Already-invalid relative targets, broken sheet targets, and permanent
  `DeletedCell` occurrences retain their existing meaning.
- Direct-cell defined-name targets use the same bounded transform while the
  definition's identity, spelling, and scope remain unchanged. Existing deleted
  targets remain deleted.
- A retained spill footprint is indivisible. It may move only when its anchor
  and every child receive the same transform, and may stay fixed only when none
  of them moves. Crossing either the start-column boundary or a lane row
  boundary is rejected when it would move only part of the footprint. Address
  overflow also rejects the complete command.
- Commands later in one ordered batch observe the post-insertion coordinate
  space while the batch still performs one rebuild and publication.

## Consequences

- Both bounded insertion axes now have exact participant policies and
  independent seeded oracle coverage.
- The command inserts canonical blanks implicitly: it moves existing content
  but does not materialize empty cell entries or derived spill children.
- References owned anywhere in the workbook may change even though physical
  cell movement is restricted to one worksheet lane.
- Range references and future range-owning features must add explicit bounded
  policies when their verticals are implemented.
- Bounded deletion, move, and copy remain distinct command verticals.

## Rejected Alternatives

### Parameterize `InsertCellsDown` with an axis

Rejected because command identity carries spreadsheet intent and future feature
policies may differ by command even when coordinate transforms look symmetric.

### Ignore references owned outside the row lane

Rejected because reference transformation follows the moved target, not the
physical location of the formula owner.

### Rebuild a spill from whichever cells remain aligned

Rejected because a retained spill footprint is one atomic calculated owner and
cannot be torn by a structural command.
