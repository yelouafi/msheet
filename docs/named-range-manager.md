# Named-Range Manager acceptance criteria

## Ownership and vocabulary

- The durable definition belongs to `packages/workbook`; scope, target sheet, bounds, and generated-source ownership survive snapshots and persistence.
- `packages/session` owns the manager read model, validation results, and serializable create/update/delete/navigation command descriptors.
- React owns only modal visibility, focus, and transient form drafts. It does not parse references, decide collisions, mutate the engine directly, or derive named-range meaning.
- A name's **scope worksheet** controls where it is visible. Its **target worksheet** is the worksheet containing the referenced cells. These may be different worksheets.

## Create, edit, and delete

- Data > Named Range Manager and the command finder open the same dialog command.
- New starts a draft from the current single selection, using an absolute, sheet-qualified reference.
- Save creates one durable definition and immediately shows it in the sorted manager list.
- Selecting a user-owned definition hydrates its exact name, scope, and reference. Save may change any of those fields atomically from the user's perspective.
- Delete removes the selected user-owned definition. Formula text is not rewritten on deletion; recalculation reports an unresolved-name error where no fallback definition exists.
- A generated definition (for example, a PivotTable-result consumer) remains inspectable and navigable but its edit, save, and delete controls are disabled.
- Re-submitting an unchanged valid definition succeeds as a no-op and does not corrupt history.

## Workbook versus worksheet scope

- Workbook-scoped names are visible from every worksheet.
- Worksheet-scoped names are visible only while resolving formulas, Go To targets, validation sources, and formula assistance for that scope worksheet.
- Name matching is case-insensitive within a scope.
- A worksheet name may have the same spelling as a workbook name and shadows it on that worksheet.
- Two different worksheets may each define the same local name.
- Renaming a local name rewrites references only on its scope worksheet. Renaming a workbook name skips worksheets where a local name shadows it.
- Removing a worksheet removes both definitions that target its cells and definitions scoped to that worksheet.

## Name and reference validation

- Names are trimmed, 1–255 characters, begin with a Unicode letter or underscore, and then contain only letters, digits, underscores, periods, or letters supported by the identifier grammar.
- Names reject whitespace, punctuation outside that grammar, `TRUE`, `FALSE`, bare `R`/`C`, A1 references, and R1C1 references.
- A name cannot duplicate another name in the same scope, ignoring case, or collide with a table name.
- References accept one in-grid A1 cell or rectangular range, optionally absolute and sheet-qualified. The manager also accepts a leading `=`.
- Empty references, unknown worksheets, named-range-to-named-range indirection, malformed references, whole-row/whole-column references, and out-of-grid references are rejected without mutation.
- Validation returns stable semantic error codes; localized message selection stays in the app.

## Reference inspection and navigation

- Every list row shows the name, semantic scope, and an absolute sheet-qualified `Refers to` value.
- Names are sorted case-insensitively, with the workbook definition before same-spelling worksheet definitions.
- Go to range selects the full referenced rectangle, activates its target worksheet, dismisses the dialog, and restores grid focus.
- Inspection and navigation remain available for generated definitions.

## Formula/reference updates after structural edits

- Inserting or deleting rows/columns and shifting cells transforms named-range bounds through the existing workbook structural transaction.
- An insertion inside or on the expanding edge grows the definition consistently with formula-reference behavior.
- A partial deletion contracts or moves the definition; deletion of its entire target removes the definition.
- Formula text using a name remains a name across structural edits; recalculation and dependency tracking resolve the transformed target.
- Name renames update cell formulas, conditional-format formulas, data-validation formulas/list sources, table formulas, and chart named-range sources only where the old scoped definition resolved.

## Undo/redo and persistence

- Create, update (including rename/scope/reference changes), and delete each contribute one session document-history entry.
- Undo restores the complete prior definition and dependent formula text; redo reapplies the command.
- Rejected commands and valid no-ops do not add a history entry.
- Native/browser persisted state retains scope metadata and target bounds. Legacy definitions without scope load as workbook-scoped.
- Hydration rebuilds canonical storage keys, ignores orphaned worksheet scopes/targets, and recalculates formulas with local-before-workbook resolution.
- Autosave serialization keeps named ranges in the existing chunked top-level record path.

## Shared menu, command-finder, and dialog commands

- The Data menu and command finder share command id `named-range-manager`, enablement, label, keywords, and runner from the central spreadsheet command registry.
- Dialog mutations dispatch `createNamedRange`, `updateNamedRange`, `deleteNamedRange`, and `navigateToNamedRange` descriptors to `SpreadsheetSession.namedRanges`.
- Dialog code never reaches into `SpreadsheetEngine` or Zustand to perform spreadsheet mutations.
- Menu/finder commands are disabled while cell editing is active and do not open over another modal.

## DOM and Bun.WebView coverage

- jsdom covers opening from Data and command finder with the shared command id, initial selection reference, create/edit/delete validation, scope selection, navigation, and undo/redo-visible state.
- Stable hooks include `named-range-manager-layer`, `named-range-row`, `named-range-new`, `named-range-name`, `named-range-scope`, `named-range-reference`, `named-range-save`, `named-range-error`, and `named-range-navigate`.
- Bun.WebView covers a real-browser flow that opens through the Data menu, creates a worksheet-scoped name, edits its reference, navigates to it, and observes the session selection.
- Browser failures capture a screenshot under `.tmp/`; automated headless package and DOM tests remain the primary safety net.
