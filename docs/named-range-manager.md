# Named-range manager

The named-range manager is a Draft + Save inspector panel ([ui-shell.md](ui-shell.md)). Data > Named range manager…
and the command finder open it (command id `named-range-manager`); it shows beside the grid and never blocks it.

## Ownership

- `packages/workbook-runtime` owns the durable definitions (name, scope, target sheet and bounds or formula, comment,
  generated-source ownership), their rebase through structural edits, and their persistence.
- `packages/session` owns the manager read model (`getWorkbookNamedRangeManagerReadModel`): every name with its scope,
  absolute `Refers to`, value, error state and what may be edited, removed or navigated; the list filter and sort the
  panel asks for; and the default `Refers to` of a new name. It also validates and runs every change
  (`dispatchNamedRangeCommand`) with stable error codes.
- The app owns the panel: which name is shown, the filter and sort choice, focus, and the draft. It never parses
  references, decides collisions or derives name meaning.
- A name's **scope** sheet is where it is visible; its **target** sheet holds the cells it refers to. They may differ.

## Panel

- A list of names (kit ListBox) with filter (all, errors, no errors, worksheet or workbook scope, defined names, table
  names) and sort (name, value, scope, `Refers to`, comment; ascending or descending), then an editor for one name.
- The editor shows the selected name, or a new one. New starts from the current selection as an absolute,
  sheet-qualified reference; when the panel opens on an empty list, the first new name refers to the selection when the
  command ran (captured before the lazy panel loads).
- Delete removes the shown name (one history entry; undo restores it). The list is multi-select (Shift and Ctrl/Cmd
  with click or arrows, Ctrl/Cmd+Space, Ctrl/Cmd+A): with more than one name selected the editor gives way to
  "Delete N names", one `deleteNamedRanges` command and one history entry. Table and generated names stay; the session
  rejects a batch that includes them, so the panel leaves them out. Go to range selects the name's rectangle and
  returns focus to the grid; the panel stays open. Generated names (PivotTable results) can be inspected and navigated
  but not edited or deleted; a table name can be renamed only.

## Draft + Save

- The draft holds only the fields the user changed. Unchanged fields always show the published definition, so
  structural edits, undo and other changes are re-resolved in place.
- Save dispatches one command and adds one history entry; an unchanged definition adds none. Cancel discards the draft
  and closes the panel; Escape in the form reverts the draft.
- While the draft is dirty, choosing another name, New, closing the panel or any rail switch waits: Save or Revert lets
  it proceed (the panel's dirty tracking).

## Revision rule

- Save sends the workbook revision the draft was edited on, and the session checks it when the command executes, so a
  command queued before Save cannot slip in under it.
- On a mismatch Save is rejected: the draft is kept, a notice in the message area asks to check `Refers to`, and the
  panel shows the re-resolved definition. The next Save is checked against the revision now shown.

## Scope and validation

- Workbook names are visible on every sheet; a worksheet name only on its scope sheet, where it shadows a workbook name
  of the same spelling. Matching ignores case. Scope cannot change after creation.
- Names are 1–255 characters, start with a letter or underscore, and are not `TRUE`, `FALSE`, `R`, `C`, or an A1 or
  R1C1 reference. A name cannot repeat another in its scope or a table name.
- `Refers to` takes one in-grid cell or rectangle, optionally absolute and sheet-qualified with a leading `=`, or a
  formula. Whole rows or columns, unknown sheets and malformed references are rejected without mutation.
- Renaming rewrites formulas, conditional-format and validation formulas, table formulas and chart sources only where
  the old scoped name resolved.
- Deleting a worksheet removes the names scoped to it; a workbook name that targeted it becomes `=#REF!`.
