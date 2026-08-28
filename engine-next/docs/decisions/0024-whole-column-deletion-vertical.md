# Decision 0024: Whole-Column Deletion Vertical

Date: 2026-08-28

Status: accepted

## Context

Whole-row deletion settled the permanent payload-free `DeletedCell` outcome for
removed formula and defined-name targets. Whole-column insertion then proved the
before-state planner across the column axis. Whole-column deletion must combine
those contracts while retaining a distinct command and column-oriented spill
ownership policy.

## Decision

- `ColumnDeletion` is the normalized positional value. It contains a stable
  `SheetId`, zero-based start column, and non-zero `u32` count. Its deleted
  interval is compared in a widened domain so deletion at `u32::MAX` is
  well-defined.
- A coordinate before the interval or on another sheet is unchanged. A
  coordinate inside the interval is removed. A later coordinate moves left by
  the count.
- `WorkbookCommand::DeleteColumns` remains an explicit command and plans every
  currently implemented participant from one immutable before-state.
- Formulas and literals whose containing cells lie inside the interval are
  removed. Surviving formulas and valid direct-cell targets transform
  independently and preserve absolute or relative axis modes.
- A removed direct-cell formula target becomes
  `FormulaReference::DeletedCell`. A removed direct-cell defined-name target
  becomes `DefinedNameTarget::DeletedCell` while the definition retains its
  identity, spelling, and scope.
- Existing deleted targets remain deleted. They resolve and print as `#REF!`
  where applicable, contribute no dependency, and cannot rebind after coordinate
  reuse or transform through later structural edits.
- A retained spill claim whose anchor is deleted is discarded. Complete claims
  after the interval move left. Deleting only through children of a surviving
  claim is rejected as an indivisible-owner conflict.
- Commands later in one ordered batch observe the post-deletion coordinate
  space while the batch still performs one rebuild and publication.

## Consequences

- Whole-row and whole-column insertion and deletion now share one semantic
  before-state discipline while retaining explicit command identities.
- Formula and name behavior distinguishes a permanently deleted target from a
  missing name, broken sheet, or already-invalid relative coordinate.
- Exact undo continues to restore retained versions rather than applying an
  inverse insertion command.
- The independent eager oracle implements column deletion and tombstone creation
  without calling production structural or formula services.

## Rejected Alternatives

### Infer column deletion from whole-row deletion through an axis flag

Rejected at the command boundary because row and column deletion are distinct
spreadsheet operations and future feature policies may diverge. Internal helpers
may share mechanics only where the semantics are actually identical.

### Leave deleted references at their former coordinate

Rejected because later coordinate reuse would silently repair the reference and
violate the permanent structural-deletion outcome settled by Decision 0022.
