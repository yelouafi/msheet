# Decision 0028: Bounded Delete-Cells-Left Vertical

Date: 2026-08-28

Status: accepted

## Context

Bounded upward cell deletion established permanent deleted-cell targets,
anchor-owned spill removal, and rejection when a surviving spill footprint is
partially removed or shifted. The horizontal counterpart must preserve those
contracts while retaining explicit row-lane geometry and a distinct command
identity.

The current public formula subset contains direct-cell references but no range
IR. This vertical therefore owns exact cell, formula, direct-name, and retained
spill-claim behavior for the implemented semantic participants.

## Decision

- `CellsLeftDeletion` is the normalized positional value. It contains a stable
  `SheetId`, zero-based start row, non-zero lane row count, zero-based start
  column, and non-zero deletion and leftward-shift count.
- Row-lane and deleted-column interval membership use widened arithmetic so
  intervals near `u32::MAX` cannot wrap.
- A coordinate on another worksheet, left of the deleted interval, or outside
  the bounded row lane remains fixed. A coordinate inside the interval and lane
  is removed. A later coordinate within the lane moves left by the deletion
  count.
- `WorkbookCommand::DeleteCellsLeft` remains an explicit command rather than an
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

- Both bounded deletion axes now preserve the permanent non-rebinding contract
  and anchor-owned spill semantics.
- Exact undo restores the retained version rather than executing an inverse
  insertion command.
- The independent eager oracle implements the horizontal bounded deletion and
  tombstone rules without calling production structural or formula services.
- Range move and copy remain distinct structural-command verticals.

## Rejected Alternatives

### Parameterize `DeleteCellsUp` with an axis

Rejected because command identity carries spreadsheet intent and future feature
policies may differ by command even when coordinate transforms look symmetric.

### Treat spill children as ordinary deleted or shifted cells

Rejected because children are derived state owned by one array anchor and
cannot outlive or transform independently from that owner.

### Ignore formulas outside the bounded row lane

Rejected because reference transformation follows the target, not the formula
owner's physical location.
