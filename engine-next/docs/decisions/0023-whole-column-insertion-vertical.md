# Decision 0023: Whole-Column Insertion Vertical

Date: 2026-08-28

Status: accepted

## Context

Whole-row insertion and deletion established the Phase 2 before-state planner,
formula and defined-name transformation contracts, retained spill-claim policy,
ordered-batch behavior, and exact retained restoration. Whole-column insertion
must prove that these contracts extend across the column axis without collapsing
the public structural command vocabulary into a generic coordinate shift.

## Decision

- `ColumnInsertion` is the normalized positional value. It contains a stable
  `SheetId`, zero-based start column, and non-zero `u32` count.
- A coordinate on another sheet or before the start column is unchanged. A
  coordinate at or after the start column moves right by the count. Mapping
  outside the `u32` coordinate domain is a typed preparation failure.
- `WorkbookCommand::InsertColumns` remains an explicit command. Shared internal
  planning mechanics do not imply a generic public `shift(dx, dy)` operation.
- The workbook planner reads one immutable pre-insertion candidate and retained
  spill-claim state. It produces final worksheet cell maps, direct-name targets,
  transformed formulas, and spill claims before changing the owned draft.
- For each valid direct-cell formula reference, the old formula placement and
  old target transform independently. Absolute and relative row/column modes
  are preserved and relative axes are re-encoded from the transformed formula
  placement.
- Already-invalid relative references and permanent `DeletedCell` occurrences
  keep their encoded meaning.
- Direct-cell defined-name targets transform through the same insertion while
  definition identity, spelling, and scope remain unchanged. Existing deleted
  targets remain deleted.
- A retained spill claim before the boundary stays fixed; a complete claim at
  or after the boundary moves with its anchor and children. Insertion through a
  retained footprint is rejected as an indivisible-owner conflict.
- Commands later in one ordered batch observe the post-insertion coordinate
  space while the batch still performs one rebuild and publication.

## Consequences

- The structural compiler now proves insertion semantics on both coordinate
  axes for every currently implemented positional participant.
- Coordinate, formula-target, relative-offset, or spill-claim overflow rejects
  the complete candidate and leaves the published version unchanged.
- The independent eager oracle implements column insertion and formula
  transformation without calling production structural or formula services.
- Whole-column deletion remains a separate vertical because it applies the
  settled permanent deleted-target policy as well as removal semantics.

## Rejected Alternatives

### Add one axis-parameterized public insertion command

Rejected because row and column insertion are distinct spreadsheet commands and
future feature policies may diverge even when their current coordinate geometry
is symmetric.

### Derive column insertion by transposing the workbook

Rejected because transposition would introduce a second, broader semantic
operation, complicate stable state and spill ownership, and obscure the direct
before-state projection being tested.
