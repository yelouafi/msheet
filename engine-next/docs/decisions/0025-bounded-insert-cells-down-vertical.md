# Decision 0025: Bounded Insert-Cells-Down Vertical

Date: 2026-08-28

Status: accepted

## Context

Whole-row and whole-column insertion and deletion established before-state
planning for every currently implemented positional participant. The first
bounded cell-lane command must preserve that discipline while distinguishing a
finite column lane from a whole-row edit. Its geometry must also settle how a
retained dynamic-array footprint behaves when only some columns or rows would
move.

The current public formula subset contains direct-cell references but no range
IR. The vertical therefore owns exact cell, formula, direct-name, and retained
spill-claim behavior without speculating about future range-reference shapes or
collapsing bounded commands into a generic coordinate shift.

## Decision

- `CellsDownInsertion` is the normalized positional value. It contains a stable
  `SheetId`, zero-based start row, non-zero downward shift count, zero-based
  start column, and non-zero lane column count.
- The command's selected rectangle is represented by the start row and shift
  count for its height plus the start column and column count for its width.
  Column-lane membership is compared in a widened integer domain so the
  interval cannot wrap near `u32::MAX`.
- A coordinate on another worksheet, above the start row, or outside the
  bounded column lane remains fixed. Other coordinates move down by the shift
  count. Mapping an existing positional participant outside the `u32` domain is
  a typed preparation failure.
- `WorkbookCommand::InsertCellsDown` remains an explicit command. It does not
  introduce a generic `shift(dx, dy)` command, an axis flag, or a speculative
  feature-participant registry.
- The workbook planner reads one immutable pre-insertion candidate and retained
  spill-claim state. It produces final worksheet cell maps, direct-name targets,
  transformed formulas, and spill claims before changing the owned draft.
- Formula placement and every valid direct-cell target project independently
  through the same bounded transform. Absolute and relative axis modes remain
  unchanged; relative axes are re-encoded from the transformed placement.
  Formulas outside the lane still update when they target a moved cell, and a
  moved formula re-encodes a target that stayed outside the lane.
- Already-invalid relative targets, broken sheet targets, and permanent
  `DeletedCell` occurrences retain their existing meaning.
- Direct-cell defined-name targets use the same bounded transform while the
  definition's identity, spelling, and scope remain unchanged. Existing deleted
  targets remain deleted.
- A retained spill footprint is indivisible. It may move only when its anchor
  and every child receive the same bounded transform, and may stay fixed only
  when none of them moves. Crossing either the start-row boundary or a lane
  column boundary is rejected when it would move only part of the footprint.
  Address overflow also rejects the complete command.
- Commands later in one ordered batch observe the post-insertion coordinate
  space while the batch still performs one rebuild and publication.

## Consequences

- Phase 2 now has its first bounded structural compiler vertical with exact
  participant policies and independent seeded oracle coverage.
- The command inserts canonical blanks implicitly: it moves existing content
  but does not materialize empty cell entries or derived spill children.
- References owned anywhere in the workbook may change even though physical
  cell movement is restricted to one worksheet lane.
- Range references and future range-owning features must add explicit bounded
  policies when their verticals are implemented; this command does not infer
  them from direct-cell behavior.
- `InsertCellsRight`, bounded deletion, move, and copy remain distinct command
  verticals.

## Rejected Alternatives

### Treat the command as a whole-row insertion plus masking

Rejected because masked post-processing would expose different participants to
different coordinate spaces and would obscure bounded reference semantics.

### Move a spill anchor and rebuild whichever children remain aligned

Rejected because retained spill footprints are atomic calculated owners. A
structural command cannot tear one footprint into independent cells.

### Ignore references owned outside the lane

Rejected because reference transformation follows the moved target, not the
physical location of the formula owner.
