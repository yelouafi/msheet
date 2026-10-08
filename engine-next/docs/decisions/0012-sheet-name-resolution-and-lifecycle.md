# Decision 0012: Sheet Name Resolution and Lifecycle

Date: 2026-08-25

Status: accepted; formula-presentation provisions superseded by Decision 0021

## Context

Formula sheet references cross a boundary between authored spelling and durable
workbook meaning. Resolving sheet names during every calculation rebuild would
make formulas silently retarget when sheets are renamed, deleted, or recreated.
Resolving names outside command execution would also leave the meaning of mixed
atomic batches dependent on host-side preparation rather than their ordered
candidate state.

The engine needs intentional semantics for current-sheet references, explicit
sheet names, rename, deletion, missing targets, name reuse, presentation, batch
ordering, and retained versions.

## Decision

The formula package has one generic occurrence-preserving AST implementation
with two explicit type states:

- `ParsedFormula` contains parsed `Current` or `Named` sheet references.
- `Formula` is durable workbook meaning and contains `Current`, `Sheet(SheetId)`,
  or `Broken` sheet references.

When `SetCellFormula` executes against the evolving private candidate, every
parsed sheet name resolves exactly once:

- a matching name becomes `Sheet(SheetId)`;
- a missing name becomes `Broken`;
- `Current` remains contextual.

Calculation never resolves sheet names. It resolves `Current` from the formula
cell address, checks whether `Sheet(SheetId)` still exists, and maps `Broken` or
an absent stable identity to `#REF!`.

Sheet lifecycle semantics are:

- rename preserves `SheetId` and formula meaning;
- rename regenerates presentation for formulas targeting that identity;
- deletion leaves the stable identity in stored formulas, which then evaluate
  and print as broken references;
- adding another sheet with the same name does not repair deleted or initially
  broken references;
- repair requires an explicit formula edit;
- normalized sheet lookup keys remain unique, while a display-only rename of
  the same sheet is permitted.

Batches are ordered. Formula name resolution sees preceding commands in the
same candidate but not later commands. Any failure discards the whole candidate.
Published and retained versions preserve their own names, formula presentation,
stored targets, and calculated results.

## Consequences

- Name reuse cannot silently change formula meaning.
- Recalculation depends only on stored formula meaning and the candidate
  workbook, not on presentation spelling or dynamic name lookup.
- Parsed and stored formulas share one AST implementation without permitting a
  parsed name to leak into published workbook state.
- Rename/delete currently fully regenerate presentation only for formulas that
  explicitly target the affected sheet. More precise token rewriting may later
  preserve additional trivia without changing these semantics.

This decision supersedes unresolved-sheet rebinding from Decisions 0001, 0003,
0005, 0009, 0010, and 0011 and their older `UnboundFormula`/
`CanonicalFormula` command-boundary terminology.
