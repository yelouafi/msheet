# Decision 0027: Bounded Delete-Cells-Up Vertical

Date: 2026-08-28

Status: accepted

## Context

Whole-row and whole-column deletion established permanent deleted-cell targets
and anchor-owned spill removal. Bounded cell insertion established finite lane
geometry and rejection when only part of a surviving spill footprint moves. The
first bounded deletion command must combine those contracts without treating
derived spill children as independent canonical cells.

The current public formula subset contains direct-cell references but no range
IR. This vertical therefore owns exact cell, formula, direct-name, and retained
spill-claim behavior for the implemented semantic participants.

## Decision

- `CellsUpDeletion` is the normalized positional value. It contains a stable
  `SheetId`, zero-based start row, non-zero deletion and upward-shift count,
  zero-based start column, and non-zero lane column count.
- Column-lane and deleted-row interval membership use widened arithmetic so
  intervals near `u32::MAX` cannot wrap.
- A coordinate on another worksheet, above the deleted interval, or outside the
  bounded column lane remains fixed. A coordinate inside the interval and lane
  is removed. A later coordinate within the lane moves up by the deletion count.
- `WorkbookCommand::DeleteCellsUp` remains an explicit command rather than an
  axis-parameterized shift or deletion operation.
- Each participant transforms its own old value on the disposable private draft
  with the same fixed transform. Any failure discards the complete draft.
- A formula or literal whose containing coordinate is removed leaves canonical
  state. Surviving formula placements and valid direct-cell targets transform
  independently and preserve absolute or relative axis modes.
- A removed direct-cell formula target becomes
  `FormulaReference::DeletedCell`. A removed direct-cell defined-name target
  becomes `DefinedNameTarget::DeletedCell` while the definition retains its
  identity, spelling, and scope. Existing deleted targets remain deleted.
- Formulas outside the lane still update when they target a moved or removed
  cell. Relative references are re-encoded from each transformed formula
  placement, and an unrepresentable offset rejects the complete candidate.
- A retained spill claim whose anchor is removed is discarded with all of its
  derived children, even when only part of the old footprint intersects the
  bounded deletion. If the anchor survives, every child must survive and must
  receive the same movement as the anchor. Removing only children or moving only
  the lane-intersecting part rejects the command as an indivisible-owner
  conflict.
- Commands later in one ordered batch observe the post-deletion coordinate
  space while the batch still performs one rebuild and publication.

## Consequences

- Bounded deletion preserves the permanent non-rebinding contract of whole-row
  and whole-column deletion.
- Spill ownership remains anchored: removing an anchor removes derived state,
  while a surviving anchor prevents partial footprint transformation.
- Exact undo restores the retained version rather than executing an inverse
  insertion command.
- The independent eager oracle implements the bounded deletion and tombstone
  rules without calling production structural or formula services.
- `DeleteCellsLeft`, move, and copy remain distinct command verticals.

## Rejected Alternatives

### Treat spill children as ordinary deleted or shifted cells

Rejected because children are derived state owned by one array anchor and
cannot outlive or transform independently from that owner.

### Keep a removed target at its former coordinate

Rejected because later coordinate reuse would silently repair the reference and
violate the permanent structural-deletion outcome.

### Ignore formulas outside the bounded lane

Rejected because reference transformation follows the target, not the formula
owner's physical location.
