# Everyday Spreadsheet Roadmap

Updated: 2026-08-20

Status: Foundation complete; remaining Milestones 6-7 scope intentionally deferred

## North Star

`msheet` should feel complete for ordinary spreadsheet work before advanced
PivotTable and chart parity becomes the primary investment again.

A user should be able to create or open a workbook, enter and organize data,
understand a selection at a glance, constrain data entry, arrange sheets,
print or export a faithful result, save a portable copy, and reopen it without
encountering a missing foundational workflow.

The goal is not to clone every Excel or Google Sheets feature. The goal is to
make the common path coherent and dependable:

```text
create/open
  -> enter and organize
  -> inspect and validate
  -> save and exchange
  -> print or export
  -> reopen without losing meaning
```

## Scope

This roadmap covers the everyday spreadsheet layer that sits below advanced
analysis features:

- Application menus and command discoverability.
- Status-bar selection summaries.
- Printing, page setup, print preview, and PDF output.
- Portable workbook open/save and file-format interoperability.
- Data validation, dropdowns, and checkboxes.
- Sheet organization and worksheet view controls.
- Common editing, fill, paste, and data-cleanup workflows.
- Hyperlinks, notes/comments, protection, and formula auditing.

Charts and PivotTables remain governed by their own roadmaps:

- [Charts Roadmap](./charts-roadmap.md)
- [PivotTables Roadmap](./pivot-tables-roadmap.md)

This roadmap does not replace those plans. It establishes the foundation gate
that should be completed before advanced chart and PivotTable parity becomes
the main product focus again.

## Foundation Gate

Advanced analytics can resume as the primary roadmap when all of the following
are true:

- [x] Status summaries are discoverable, configurable, responsive, and
  locale-aware.
- [x] Users can print a selection, active sheet, or workbook through a real
  preview with practical page setup controls.
- [x] Users can download and reopen a portable native workbook without relying
  on one browser's local storage.
- [x] XLSX import/export has a documented compatibility baseline and preserves
  the common workbook features that `msheet` supports.
- [x] Data validation supports useful dropdown and checkbox workflows.
- [x] Sheets can be duplicated, reordered, moved, hidden, and unhidden.
- [x] Rows and columns can be grouped and collapsed, and common worksheet view
  settings are available.
- [x] The common workflows above have keyboard access, undo/redo where
  applicable, persistence coverage, and real-browser smoke coverage.

The gate does not require macros, real-time collaboration, external data
connections, complete XLSX fidelity, or every desktop print option.

## Existing Baseline

As of 2026-08-02, `msheet` already has a strong base:

- Canvas grid rendering, selection, formula editing, and formula assistance.
- Undo/redo, browser clipboard integration, basic Paste Special, and autofill.
- Row and column insertion, deletion, resizing, hiding, and showing.
- Find, Replace, Go To, and a partial Go To Special workflow.
- Number formats, custom formats, fonts, fills, borders, alignment, wrapping,
  merging, and conditional formatting.
- Worksheet filters, value/color sorting, tables, table totals, custom table
  sorting, and duplicate removal for tables.
- Frozen panes and zoom.
- Sheet add, rename, delete, and navigation.
- CSV/TSV import and active-sheet export.
- Browser-local autosave.
- A session-owned status bar with Count, Average, Sum, Ready/Edit state, and
  zoom controls.
- Advanced chart, PivotTable, slicer, timeline, and PivotChart foundations.

The main issue is therefore not a weak grid engine. It is an incomplete
everyday product shell around an increasingly capable engine.

## Roadmap Rules

1. Complete vertical slices. Do not ship a toolbar button whose workbook,
   session, persistence, undo/redo, and structural-edit semantics are still
   undefined.
2. Keep the durable model separate from browser effects. File pickers,
   downloads, `window.print`, clipboard access, and DOM focus remain app-side.
3. Do not implement printing as a screenshot of the current viewport. Print
   output must be paginated from workbook content and print settings.
4. Do not make React derive spreadsheet meaning or page geometry. Session owns
   semantic read models and commands; renderer owns geometry and placement.
5. Preserve workbook meaning across copy/paste, fill, sort, row/column edits,
   sheet operations, persistence, and file round trips.
6. Keep `locale`, `functionLanguage`, and `displayLanguage` separate.
7. Prefer shared command descriptors so menus, toolbar controls, context menus,
   shortcuts, and the command finder dispatch the same semantic commands.
8. A milestone is complete only when its exit criteria and layer-appropriate
   tests pass.
9. Update this document when a milestone changes state or a product decision
   changes its scope.

## Architecture Targets

### `packages/workbook`

Own durable spreadsheet meaning:

- Per-sheet print settings, print areas, manual page breaks, and repeating
  title rows/columns.
- Portable document serialization and persistence adapters.
- XLSX/ODS import-export semantics or a dedicated headless adapter consumed by
  workbook.
- Data-validation rules and range bindings.
- Hyperlinks, notes, protection metadata, sheet visibility, sheet order, tab
  color, row/column groups, and worksheet view settings that belong in the
  document.
- Structural transformations and command-level mutation APIs for the features
  above.

Workbook must remain DOM-free, React-free, and browser-free.

### `packages/session`

Own semantic UI-facing behavior:

- Status-bar read models and selection calculations.
- Print scope and print-dialog read models.
- File command availability without performing browser file effects.
- Data-validation authoring read models and commands.
- Sheet organization, grouping, protection, link, note, and auditing commands.
- Undo/redo integration and command descriptors.
- Shared command registry inputs for menus, command finder, toolbar, context
  menus, and shortcuts.

### `packages/interaction`

Own normalized input intent:

- Menu/shortcut command intents where normalization is useful.
- Validation-dropdown keyboard intent.
- Group expand/collapse intent.
- Page-break drag intent after renderer hit testing.
- Hyperlink activation versus cell-selection intent.

It must not receive DOM nodes or React events.

### `packages/renderer`

Own presentation geometry:

- Paginated print/page-layout view models.
- Automatic and manual page-break placement.
- Printable cell, table, PivotTable, chart, and sheet-object placement.
- Row/column group controls and hit-test targets.
- Validation dropdown anchors, note indicators, hyperlink styling state, and
  protected-range presentation geometry.
- Viewport-aware placement for any DOM overlay.

### `apps/msheet`

Own browser presentation and host effects:

- File/Edit/View/Insert/Format/Data menu presentation.
- Browser file pickers, downloads, native print dialog invocation, and PDF
  delivery.
- DOM focus, keyboard menu mechanics, pointer capture, transient form drafts,
  and localized labels.
- User-level status-bar preferences and other presentation preferences that do
  not belong in workbook persistence.
- Mechanical rendering of session read models and renderer view models.

### `packages/core`

Own only package-neutral value types and pure helpers that genuinely need to be
shared below workbook composition. Do not move feature orchestration into
`core`.

## Concept Map

```mermaid
flowchart TD
  A["Workbook document"] --> B["Session read models and commands"]
  B --> C["Renderer frame and overlay view models"]
  C --> D["React application shell"]
  D --> E["Browser file, print, focus, and clipboard effects"]
  E --> F["Portable file or printed output"]
  F --> A
  G["Menus, toolbar, shortcuts, command finder"] --> B
  H["Pointer and keyboard intents"] --> B
  H --> C
```

## Milestone 0: Command Shell and Status Bar

Status: Complete

### Progress

- [x] The session read model exposes count-nonblank, count-numbers, sum,
  average, minimum, and maximum with bounded large-selection work and pinned
  blank, mixed, formula-result, error, overlapping, and multi-range semantics.
- [x] The app provides a responsive primary-calculation picker, configurable
  visible summaries, app-local preference persistence, and spreadsheet-locale
  number formatting with DOM and real-browser coverage.
- [x] A desktop File/Edit/View/Insert/Format/Data shell, the command finder,
  global shell shortcuts, toolbar host commands, and CSV/TSV effects consume
  one bound command registry backed by session command descriptors.
- [x] Specialized toolbar submenus dispatch through the root registry, while
  grid context-menu structural descriptors share canonical command identities
  with the desktop menus and command finder.

Make existing capability discoverable and finish the quick-calculation surface
before introducing larger document features.

### Deliverables

- Add a desktop menu shell with at least File, Edit, View, Insert, Format, and
  Data entry points.
- Use the same semantic command descriptors for menus, toolbar controls,
  context menus, shortcuts, and the command finder.
- Preserve the compact icon toolbar as a fast path rather than the only path.
- Add `minimum` and `maximum` to the status-bar session read model.
- Expose unambiguous summary fields:
  - Count of nonblank values.
  - Count of numeric values.
  - Sum.
  - Average.
  - Minimum.
  - Maximum.
- Let users choose which summaries are shown.
- Persist summary visibility as an app/user preference, not workbook state.
- In narrow layouts, always show one primary summary instead of hiding all
  aggregates.
- Let the primary summary open a calculation picker similar to Google Sheets.
- Format summaries using the workbook's spreadsheet locale and number-format
  semantics where practical.
- Preserve bounded work for very large and multi-range selections.
- Consider click-to-copy for a displayed summary after the baseline behavior is
  complete.

### Model direction

```ts
interface SpreadsheetStatusBarSelectionReadModel {
  countNonBlank: number;
  countNumbers: number;
  sum: number | null;
  average: number | null;
  minimum: number | null;
  maximum: number | null;
}
```

The session should expose facts. The app decides which facts are visible for a
particular user and viewport.

### Exit criteria

- A numeric multi-cell selection exposes all six calculations.
- Text-only, mixed, blank, overlapping, formula-result, error, and multi-range
  selections have pinned semantics.
- At least one summary remains discoverable on a narrow viewport.
- Menu and command-finder entries dispatch the same underlying commands.
- Session, app DOM, and real-browser tests cover the behavior.

## Milestone 1: Printing and Page Setup

Status: Complete

### Progress

- [x] Slice 1A adds normalized, durable per-sheet orientation, paper, margin,
  scaling, gridline, and heading settings with snapshot, persistence, and undo
  coverage.
- [x] Selection, active-sheet, and workbook print scopes are transient session
  state and feed a renderer-owned deterministic paginator.
- [x] File > Print and `Ctrl+P`/`Cmd+P` open a localized preview with page
  count, page boundaries, page-setup controls, and a browser print/PDF handoff.
- [x] DOM and Bun.WebView coverage verify the preview and browser-print effect.
- [x] A real Chrome print-to-PDF regression compares preview and final-output
  page count, physical paper size, rasterized margins, two-axis scale, manual
  page clipping, and print-area exclusion.
- [x] Slice 1B now includes durable multi-range print areas that follow
  structural edits, survive native-file round trips, and are shared by File
  menu commands and the print preview.
- [x] Durable row and column page breaks can be inserted, moved, removed, and
  cleared through shared commands; they follow structural edits, drive
  renderer pagination, and have localized preview indicators plus native-file,
  DOM, and real-browser coverage.
- [x] Durable repeating title rows and columns can be derived from the current
  selection and cleared through shared commands; they follow structural edits,
  repeat without duplicate page content in renderer pagination, include title
  cells outside the print area, and have native-file, DOM, and real-browser
  coverage.
- [x] Durable left, center, and right header/footer fields support page number,
  page count, workbook name, sheet name, date, time, and bounded custom text;
  renderer-owned page bands resolve them after whole-job pagination, and
  native-file, undo, DOM, and real-browser coverage verifies the workflow.
- [x] The baseline Slice 1B page-semantics workflow is complete. Focused DOM
  and real-browser coverage verifies that print preview remains usable with
  frozen panes and that freezing does not silently become repeating titles;
  page-order and center-on-page options remain optional follow-up conveniences.
- [x] The first Slice 1C formatted-grid increment prints merged ranges across
  page fragments, explicit workbook border edges, and resolved conditional
  cell-format styles from renderer-owned geometry, with session, renderer, DOM,
  and real-browser coverage.
- [x] The second Slice 1C increment prints table header, banding, emphasized
  column, and total-row presentation; materializes generated PivotTable cells
  with their semantic palette; and defines renderer-owned text behavior:
  overflow crosses only blank transparent cells on the same page, clip stays in
  the source cell, and wrap stays within the source cell and row height.
- [x] The third Slice 1C increment prints evaluated color-scale fills plus
  positive and negative data bars with custom colors, mixed-sign axes, and
  show-value behavior. Renderer-owned geometry mirrors the grid presentation,
  data bars block neighboring text overflow, and DOM plus real-browser coverage
  verifies the result.
- [x] The fourth Slice 1C increment prints ordinary charts and PivotCharts from
  their durable cell anchors using renderer-owned page geometry. Objects remain
  on the page that owns their anchor and clip at printable page boundaries with
  a visible warning; slicers and timelines render named warning placeholders
  instead of disappearing silently.
- [x] Slice 1C is complete for workbook content currently supported by the
  engine.
- [x] The icon-set follow-up is complete end to end for colored/gray three-arrow
  sets and unrimmed/rimmed three-traffic-light sets. Durable numeric, percent,
  percentile, and formula cutoffs support reverse order and icon-only display;
  canvas and print share renderer-owned icon presentation, native files are
  lossless, and standard XLSX import/export preserves the supported families.
- [x] The canonical OOXML codec now maps the complete durable Slice 1A/1B
  print model: page setup and margins, actual/percentage/fit scaling,
  gridlines/headings, multiple print areas, repeating rows/columns, manual row
  and column breaks, and supported simple header/footer fields. A real
  LibreOffice fixture plus generated Microsoft SDK/LibreOffice gates cover the
  exchange boundary.

Ship a useful print workflow before adding advanced desktop page-layout depth.

### Slice 1A: Print model and basic preview

- Add durable per-sheet print settings.
- Add transient print scope for:
  - Selected cells.
  - Active sheet.
  - Entire workbook.
- Add `Ctrl+P`/`Cmd+P` and File > Print.
- Build a print preview that shows page count and page boundaries.
- Support portrait and landscape orientation.
- Support common paper sizes plus a normalized custom size contract.
- Support normal, narrow, wide, and custom margins.
- Support actual size, percentage scaling, fit to width, fit to height, and fit
  to page.
- Support printing gridlines and row/column headings.
- Hand the prepared output to browser printing and PDF save/download effects.

### Slice 1B: Spreadsheet page semantics

- Add a durable print area.
- Add automatic and manual page breaks.
- Allow manual page breaks to be inserted, moved, cleared, and previewed.
- Add repeating title rows and columns.
- Keep frozen rows/columns independent from print-title repetition. Users set
  repeating title rows or columns explicitly from the current selection;
  freezing panes must not change print settings implicitly.
- Add headers and footers with page number, page count, workbook name, sheet
  name, date, time, and custom text fields.
- Add page order and center-on-page options if needed after v1 usage.

### Slice 1C: Complete workbook content

- Print formatted cells, merged ranges, borders, hidden/filtered state, tables,
  conditional formats, PivotTable generated regions, and supported sheet
  objects consistently.
- Define explicit clipping and overflow behavior.
- Define how charts, slicers, timelines, and other floating objects cross page
  boundaries.
- Never silently omit unsupported content; preview should identify a known
  limitation.

### Model direction

```ts
interface WorksheetPrintSettings {
  orientation: "portrait" | "landscape";
  paperSize: PrintPaperSize;
  margins: PrintMargins;
  scaling: PrintScaling;
  printGridlines: boolean;
  printHeadings: boolean;
  printArea?: SelectionRange[];
  repeatRows?: AxisRange;
  repeatColumns?: AxisRange;
  manualRowBreaks?: number[];
  manualColumnBreaks?: number[];
  headerFooter?: WorksheetHeaderFooter;
}
```

Print scope is a session/app concern and should not be persisted as worksheet
page setup.

### Exit criteria

- Preview and final output agree on page count, scale, margins, and content.
- Selection, sheet, and workbook scopes are tested.
- Page settings survive save/reload and native-file round trips.
- Pagination has deterministic headless tests.
- Browser printing has a repo-local WebView smoke test.
- Print preview remains usable with frozen panes, hidden rows/columns, tables,
  PivotTables, and at least one chart object.

## Milestone 2: Portable Workbook Lifecycle and Interoperability

Status: Complete for the documented XLSX compatibility contract; future
feature families extend the same canonical codec.

### Progress

- [x] Slice 2A defines a versioned `.msheet` JSON envelope, a typed validation
  surface, and a version-zero migration around the workbook's complete durable
  persistence snapshot.
- [x] File > New, Open, and Save a Copy plus `Ctrl`/`Cmd` shortcuts use an
  atomic runtime replacement path, localized failures, app-owned file identity,
  and browser-local autosave recovery without persisting `displayLanguage`.
- [x] Workbook, session, app DOM, and Bun.WebView tests cover rich semantic
  round trips, download/edit/reopen, clean-document replacement, recovery
  identity, and malformed or future-version rejection.
- [x] Slice 2B.1 establishes safe `.xlsx` import/export for sheet order and
  names, common cell values and formulas, core formatting, merged cells,
  dimensions, hidden axes, and frozen panes. A published compatibility matrix,
  structured warnings, atomic replacement, lazy browser loading, and workbook,
  session, DOM, and Bun.WebView coverage define the initial baseline.
- [x] Slice 2B.2a maps workbook-scoped named ranges, table structure/style and
  standard totals, worksheet/table filter regions, practical print settings,
  and the conditional-format families shared by msheet and Excel. Unsupported
  subsets remain explicit structured warnings, with workbook and real-browser
  round-trip coverage.
- [x] Slice 2B.2b maps supported images, chart families, combinations,
  secondary axes, PivotTables, and PivotCharts through owned OOXML/XLSX
  records and externally validated package parts.
- [x] Standalone `@msheet/xlsx`, `@msheet/workbook-xlsx`, and
  `@msheet/msheet-format` packages keep workbook/session format-agnostic; the
  app-hosted adapter registry is the production path.
- [x] Slice 2C PDF delivery is complete through the print pipeline; ODS remains
  explicitly deferred until the XLSX mapping is stable.

Make local storage a recovery convenience rather than the only durable home of
a workbook.

### Slice 2A: Native workbook files

- Define a versioned native `msheet` document envelope.
- Support New, Open, Download/Save a Copy, and safe replacement of the current
  document.
- Preserve workbook content, settings, print setup, named ranges, tables,
  filters, conditional formats, charts, PivotTables, and supported metadata.
- Add migrations for old native format versions.
- Validate before replacing the active workbook; failed imports must not
  destroy the current document.
- Keep browser-local autosave as recovery state with clear document identity.
- Separate file name/host metadata from spreadsheet semantics where
  appropriate.

### Slice 2B: XLSX baseline

Compatibility status: [XLSX Compatibility Baseline](./xlsx-compatibility.md)

The production OOXML/XLSX packages and workbook adapter are tracked in the
[OOXML I/O Roadmap](./ooxml-roadmap.md).

- Import and export common cells, formulas, formats, merged cells, dimensions,
  hidden rows/columns, frozen panes, sheets, named ranges, filters, tables,
  print settings, validation, hyperlinks, notes, and charts to the extent
  supported by `msheet`.
- Publish a compatibility matrix with `preserved`, `approximated`, `flattened`,
  and `unsupported` outcomes.
- Report import/export warnings instead of silently dropping workbook meaning.
- Warn about recognized unsupported content and omit it. XLSX export creates a
  clean package from supported durable meaning; it does not replay opaque source
  parts.

### Slice 2C: Additional exchange formats

- Keep CSV/TSV as single-sheet data exchange.
- Add PDF through the print pipeline.
- Consider ODS after the XLSX mapping and native format are stable.
- Treat HTML export and image export as optional presentation features, not
  workbook persistence.

### Exit criteria

- A native file can be downloaded, opened in a clean browser state, edited,
  downloaded again, and reopened without semantic loss.
- Malformed or future-version files fail safely with actionable errors.
- XLSX round-trip fixtures cover every item in the published baseline.
- Unsupported features produce visible warnings.
- `displayLanguage` remains outside workbook persistence.

## Milestone 3: Data Validation, Dropdowns, and Checkboxes

Status: Complete

Add reliable structured data entry rather than treating dropdowns as a purely
visual cell decoration.

### Progress

- [x] Slice 3A adds durable literal-list rules with allow-blank, allow/warn/
  reject behavior, custom invalid-entry messages, native persistence, undo,
  structural row/column tracking, direct-edit and batch-write enforcement,
  session commands/read models, a keyboard-accessible renderer-owned dropdown,
  and Data menu configuration. Workbook, session, renderer, DOM, and WebView
  coverage are in place.
- [x] Slice 3B (M3.2) adds live list sources from durable cell ranges and
  existing named ranges. Source order is row-major; blank values are skipped;
  duplicates are removed case-insensitively while preserving the first value.
  Formula results use their formatted scalar display. Broken and empty sources
  remain durable and expose actionable errors, and source references remain
  absolute for copy/fill. Workbook, session, renderer, DOM, native round-trip,
  structural-edit, and WebView coverage are in place.
- [x] Slice 3C (M3.3) adds the boolean-backed checkbox vertical slice with
  native persistence, structural tracking, localized dialog/errors, semantic
  click/Space toggles, and session undo/redo. At this milestone, custom-formula,
  Paste Special, Go To Special, and XLSX validation mapping remained deferred.
- [x] Slice 3D (M3.4) adds whole-number and decimal validation through one
  comparison model with equal, not-equal, greater/less-than, inclusive
  greater/less-than, between, and not-between operators. Numeric operands and
  ordinary cell input use the workbook locale and separator settings. Empty
  input follows `allowBlank`; text, booleans, temporal input, and errors are
  invalid numeric content. A formula entered into a validated cell is checked
  against its calculated scalar result: numeric results are compared, empty
  results follow `allowBlank`, and text/boolean/error results are invalid.
  Validation runs when the formula-backed cell is written; later recalculation
  caused by a precedent change does not reject that precedent write. Allow,
  warn, and reject behavior is shared by the editor, formula bar, paste, clear,
  and batch-write paths. Native persistence, structural tracking, session
  undo/redo, localized dialog/errors, and workbook/session/DOM/WebView coverage
  are in place. At this milestone, custom-formula validation, Paste Special
  validation transfer, Go To Special, and XLSX validation mapping remained
  deferred.
- [x] Slice 3E (M3.5) makes validation part of the session-owned rich
  clipboard. Normal copy/paste replaces validation across the destination
  footprint before validating the pasted cell batch; cut/paste moves clipped
  rule coverage without rejecting source clears; tiled paste repeats rules;
  list source references stay absolute; and a Validation-only Paste Special
  mode changes rules without changing cell content. Failed pasted writes roll
  the projected rule replacement back atomically, and undo/redo restores cells
  and rules together. Session, DOM, and WebView coverage are in place. Fill-handle
  propagation, external clipboard interchange, custom-formula validation, Go To
  Special, and XLSX validation mapping remained deferred at this milestone.

- [x] Slice 3F (M3.6) adds text-length validation through the shared comparison
  model. Bounds are locale-neutral non-negative integers and may be constants or
  formula operands; calculated cell values use the workbook's Excel-compatible
  character and canonical-number semantics. Reject/warn/allow behavior,
  allow-blank, undo/redo, clipboard and Paste Special transfer, native
  persistence, localized EN/FR UI, DOM, and Bun.WebView coverage are in place.
- [x] Slice 3G (M3.7) adds custom-formula validation with formulas evaluated
  relative to each validated cell against the complete proposed write batch.
  FALSE, zero, and blank formula results are invalid; TRUE, non-zero, and text
  results are valid; and formula errors preserve Excel's behavior of ignoring
  validation until the formula error is corrected. Allow-blank, reject/warn/
  allow, editor, formula bar, paste, clear, batch writes, undo/redo, clipboard
  rebasing, structural edits, native persistence, localized EN/FR UI, DOM, and
  Bun.WebView coverage are in place.
- [x] Roadmap correction: date and time comparison validation is already
  implemented through the shared comparison model, including locale-aware
  operands, all supported comparison operators, persistence, session commands,
  localized EN/FR UI, and DOM/Bun.WebView coverage.
- [x] Slice 3H (M3.8) makes autofill validation-aware. The source rule pattern
  is tiled through fill-handle extensions in all four directions, including
  series fills and partial rule coverage. Relative formula operands and custom
  formulas rebase per tile while absolute range and named-range references stay
  fixed. Destination validation is replaced before the generated cell batch is
  checked; compatible repeated tiles and their contiguous ranges are coalesced,
  and the complete replacement plan is installed in one workbook mutation.
  Rejected fills roll back cells and rules together, and a successful fill is
  one undo/redo operation. Session, DOM, scale-regression, and Bun.WebView
  coverage are in place.
- [x] Slice 3I (M3.9) adds Data Validation as a first-class Go To Special
  target. It finds every cell covered by any validation rule within the current
  single-cell, bounded-range, or multi-range search scope and returns compact,
  coalesced multi-range selections. A no-match result leaves the current
  selection unchanged. The dialog option is enabled with EN/FR localization,
  and workbook, session, DOM, and Bun.WebView coverage are in place. XLSX
  validation import/export followed in Slice 3J.
- [x] Slice 3J (M3.10) maps standard and x14 list, numeric, date, time,
  text-length, and custom-formula validation through the canonical XLSX codec.
  Checkbox presentation exports as an explicit TRUE/FALSE approximation, and
  unsupported dynamic sources or metadata produce structured compatibility
  warnings. Workbook-adapter round trips plus Microsoft Open XML SDK and
  LibreOffice gates cover the exchange boundary.

### Slice 3A: Literal-list validation vertical slice

Keep this slice intentionally narrow: a selected range can be constrained to a
durable literal list, configured from the Data menu, and used through a
renderer-owned in-cell dropdown. Invalid direct edits and batch writes are
rejected atomically when configured to reject; warning and allow modes preserve
the entered value. Range and named-range sources, checkboxes, and XLSX mapping
are separate slices.

### Domain deliverables

- Add durable validation-rule identities and range bindings.
- Support rules for:
  - List of literal values.
  - List from a range or named range.
  - Checkbox/boolean values with configurable checked and unchecked values.
  - Whole number and decimal comparisons.
  - Date and time comparisons.
  - Text length.
  - Custom formula.
- Support allow-invalid, reject-input, and warning behavior.
- Support optional input help and invalid-input messages.
- Define blank-value behavior explicitly.
- Add rule copy, move, clear, and range-edit commands.

### Session and UI deliverables

- Add a data-validation panel/read model.
- Render list validation as an in-cell dropdown with keyboard navigation.
- Render checkboxes mechanically from validation semantics.
- Expose invalid cells and validation help without replacing the cell editor.
- Add paste behavior that can preserve, replace, or omit validation according
  to Paste Special semantics.
- Enable the Data Validation target in Go To Special.

### Structural and interop requirements

- Validation references must follow row/column insertion, deletion, move,
  copy, fill, sort, sheet rename, and named-range changes.
- Rules must persist in native files and map through the XLSX baseline.
- Filter and table operations must preserve validation meaning.

### Model direction

```ts
interface DataValidationRule {
  id: DataValidationRuleId;
  ranges: SelectionRange[];
  condition: DataValidationCondition;
  invalidBehavior: "allow" | "warn" | "reject";
  allowBlank: boolean;
  inputMessage?: ValidationMessage;
  errorMessage?: ValidationMessage;
  presentation?: ValidationPresentation;
}
```

### Exit criteria

- Literal dropdown, range dropdown, checkbox, numeric, date, and custom-formula
  rules work through direct editing and paste.
- Invalid-entry behavior is consistent between grid and formula-bar editing.
- Rule references survive structural edits and round trips.
- Workbook, session, renderer, app DOM, and WebView tests cover the feature.

## Milestone 4: Sheet Organization and Worksheet Views

Status: Complete

Make multi-sheet workbooks and large worksheets manageable.

### Progress

- [x] Slice 4A adds workbook-owned sheet reordering over the durable
  `sheetOrder`, a serializable session command, and one-step undo/redo. Existing
  add, rename, and delete sheet commands now participate in the same session
  history. The app exposes keyboard-accessible Move Left/Right commands plus
  pointer-drag reordering with a visible insertion marker, localized feedback,
  active-sheet preservation, native round-trip coverage, DOM coverage, and a
  real-browser Bun.WebView acceptance flow. Visibility and tab colors are
  separately scoped slices.
- [x] Slice 4B adds atomic workbook-owned sheet duplication and Move or Copy
  placement. Copies receive fresh sheet, table, validation, conditional-format,
  PivotTable/source, slicer/chart, and object identities while sheet-local
  formula, table, range, chart, PivotTable, and slicer references follow the
  copy. Workbook-scoped named ranges remain shared references. The session
  exposes serializable duplicate and move/copy commands, a destination-position
  read model, active-copy selection, and one-step undo/redo. The app adds a
  localized accessible Move or Copy dialog, direct Duplicate Sheet command,
  feedback, DOM coverage, native round-trip coverage, and a real-browser
  Bun.WebView acceptance flow. The copied workbook state is covered by the
  canonical XLSX codec; sheet visibility and tab colors followed separately.
- [x] Slice 4C adds durable visible/hidden worksheet metadata with legacy
  native-file compatibility and a workbook invariant that always preserves at
  least one visible sheet. Hidden sheets remain in `sheetOrder`, continue to
  participate in formulas and workbook ownership, and are excluded from tabs,
  workbook printing, Go To activation, and new PivotTable destinations. The
  session exposes serializable hide/unhide commands, a hidden-sheet read model,
  visible-tab-aware move semantics, active-sheet fallback, and one-step
  undo/redo. The app adds localized Hide Sheet and Unhide Sheet commands plus
  an accessible focused recovery dialog, feedback, DOM coverage, native
  round-trip coverage, canonical XLSX visibility preservation, and a
  real-browser Bun.WebView acceptance flow.
- [x] Slice 4D adds optional normalized worksheet tab-color metadata with
  legacy native-file compatibility, workbook-owned set/clear semantics, copy
  inheritance, and no calculation/filter/PivotTable refresh work. The session
  exposes a serializable tab-color command, a sheet-specific read model,
  colored visible-tab models, and one-step undo/redo. The app adds a localized,
  keyboard-accessible palette dialog with preset, custom, and no-color choices,
  durable tab indicators for active and inactive sheets, All Sheets color
  markers, feedback, DOM coverage, native round-trip coverage, and a
  real-browser Bun.WebView acceptance flow. The canonical XLSX codec now
  preserves both worksheet tab colors and the workbook MRU custom-color list
  used by this palette. Theme/indexed/tinted source tab colors normalize to
  concrete RGB with a compatibility warning.
- [x] Slice 4E adds durable, strictly nested row and column outline groups with
  legacy native-file compatibility, validation, copy inheritance, and
  structural-edit transforms. Session-owned Group/Ungroup and expand/collapse
  commands participate in one-step undo/redo, while collapsed visibility stays
  independent from manual hide and filter state. Renderer-owned accessible
  controls are placed in row/column headers across scroll and frozen panes;
  context-menu, print, DOM, renderer, native round-trip, and Bun.WebView coverage
  pin the foundation. The canonical XLSX codec now preserves outline depth and
  collapsed state for both axes.
- [x] Slice 4F adds durable per-sheet worksheet gridline visibility with a
  visible-by-default legacy fallback, copy inheritance, native validation and
  round trips, and a workbook mutation exposed as a serializable session
  command with one-step undo/redo. Renderer-owned canvas painting suppresses
  only interactive cell grid strokes while retaining document borders,
  selections, headers, and independent print-gridline settings. The app adds a
  localized checked View-menu command and accessible toolbar toggle with
  editing-aware availability, backed by workbook, session, renderer, DOM, and
  Bun.WebView coverage. Formula-bar visibility, headings, Show Formulas, and
  page-layout modes were completed as separately scoped follow-up increments.
- [x] Slice 4G adds app-persisted Normal, Page Layout, and Page Break Preview
  modes with localized, accessible View-menu radio commands. Renderer-owned
  geometry consumes the active sheet's print-pagination read model to place
  paper boundaries, margin guides, automatic and manual break indicators,
  shaded non-print regions, and page labels without changing workbook state,
  selection, undo history, or cell geometry. Disjoint print areas retain
  separate boundaries and region-scoped breaks; revision-cached pagination and
  a spatial page-grid index keep selection-only frames and large-sheet viewport
  paints bounded. Mode changes restore grid or in-cell editing focus and are
  covered by session, renderer, DOM, preference, and Bun.WebView tests.
- [x] The remaining view-control increment adds app-persisted formula-bar and
  worksheet-heading visibility plus Show Formulas. Renderer-owned cell sources,
  layout, and hit testing consume the preferences without changing workbook
  state or document history, with focused DOM and Bun.WebView coverage.
- [x] Slice 4H adds horizontal, vertical, and combined split panes as
  per-user, per-sheet app preferences. Renderer-owned pane geometry, clipping,
  active-pane hit testing, independent scroll lanes, and DOM-overlay placement
  are paired with headless divider-drag intents. Split panes remain mutually
  exclusive with durable frozen panes and have renderer, interaction, DOM,
  persistence, and Bun.WebView coverage.

### Slice 4A: Sheet ordering and command history

- Move an existing sheet to a validated zero-based workbook position without
  changing its stable identity, name, content, or formula references.
- Keep `sheetOrder` as the durable source of tab order and preserve it through
  native save/reopen without introducing new worksheet metadata.
- Route add, rename, delete, and move mutations through session document
  history while keeping sheet activation outside the undo timeline.
- Expose Move Left and Move Right through the accessible sheet menu and map a
  completed tab pointer drag to the same semantic move command.
- Keep pointer capture, drag threshold, insertion feedback, focus, and browser
  event mechanics app-side.

### Slice 4B: Sheet duplication and Move or Copy placement

- Duplicate cells, formatting, borders, merges, dimensions, filters, hidden
  rows/columns, frozen panes, validation, conditional formats, print settings,
  tables, charts, PivotTables, slicers, and supported worksheet metadata in one
  workbook operation.
- Allocate fresh durable identities and collision-free display names for every
  copied sheet-owned entity. Rewrite explicit self-sheet and copied-table
  formulas, range sources, PivotTable sources, object sources, and slicer
  connections to their copied counterparts.
- Keep workbook-scoped named ranges shared: a copied formula that uses a named
  range continues to address that workbook name instead of creating an
  ambiguous duplicate.
- Expose insertion positions as a session read model and dispatch the same
  semantic Move or Copy command from the app dialog. React owns only modal
  focus, transient checkbox/select state, and localized labels.
- Activate a successful copy at A1, preserve identity when moving, and record
  each duplicate/move/copy as one undoable document-history entry.
- Preserve copied content and tab order through native save/reopen. Keep XLSX
  assertions deferred until the parser issue blocking the XLSX baseline is
  resolved.

### Slice 4C: Sheet visibility and recovery

- Persist visible/hidden worksheet metadata without removing hidden sheets
  from durable workbook order, formula resolution, named ranges, tables,
  PivotTables, charts, or other sheet-owned content.
- Reject hiding or deleting the last visible worksheet, normalize legacy
  native workbooks as visible, and reject native documents with invalid
  visibility metadata or no recovery path.
- Expose only visible sheets as tabs and activation targets. When the active
  sheet is hidden, move focus and selection to the nearest remaining visible
  tab while keeping sheet activation outside document history.
- Keep tab moves based on visible positions while translating them back to the
  full durable order, so hidden sheet ownership and placement are not lost.
- Exclude hidden sheets from entire-workbook print output and new PivotTable
  destinations while leaving them valid formula and data sources.
- Expose Hide Sheet and Unhide Sheet through the accessible sheet menu. React
  owns only dialog focus, dismissal, the transient selected hidden sheet, and
  localized presentation.
- Preserve visibility through native save/reopen and one-step session
  undo/redo. Keep XLSX assertions deferred until the parser issue blocking the
  XLSX baseline is resolved.

### Slice 4D: Worksheet tab colors

- Store an optional normalized hex tab color on each worksheet. Legacy native
  workbooks without the field retain the no-color default, while malformed
  native metadata is rejected before opening.
- Set or clear the color through a workbook-owned mutation that does not
  recalculate formulas, reapply filters, or refresh automatic PivotTable
  sources.
- Preserve a source worksheet's tab color when duplicating it and preserve all
  tab colors through native save/reopen.
- Expose a sheet-specific read model plus a serializable session command, and
  record each successful change as one undoable document-history entry.
- Expose presets, a browser-native custom-color input, and an explicit no-color
  choice through a localized modal. React owns transient palette state,
  dismissal, focus trapping, and focus return.
- Render the durable color consistently on active and inactive visible tabs and
  in the All Sheets menu without changing sheet activation semantics.
- Preserve worksheet tab colors and the workbook MRU custom-color list through
  the canonical XLSX codec. Normalize theme/indexed/tinted source tab colors to
  durable concrete RGB with a compatibility warning.

### Slice 4E: Row and column grouping foundation

- Store durable row and column outline groups as stable identities with
  inclusive bounds and collapsed state. Allow disjoint or strictly nested
  groups, reject duplicate or partially overlapping ranges, and normalize
  legacy workbooks to empty outlines.
- Keep collapsed outline visibility separate from manual row/column hiding and
  filter-hidden rows. Effective grid, navigation, formula, chart, region, and
  print visibility composes these sources without overwriting any of them.
- Transform group bounds through row/column insertion and deletion, preserve
  them when duplicating a worksheet, and remove a group cleanly when its last
  covered axis entry is deleted.
- Expose selection-derived Group/Ungroup commands plus an explicit serializable
  expand/collapse command through session structural history. Each successful
  operation is one undoable document change.
- Derive expand/collapse placement in renderer header coordinates, including
  scrolling, frozen panes, adjacent collapsed edge groups, and nesting levels.
  Dedicated depth-aware outline gutters render Excel-style span brackets,
  numbered depth selectors, and end-mounted expand/collapse controls while
  keeping header labels clear. React renders these models mechanically and
  dispatches their command descriptors through an app-side session bridge.
- Apply a numbered outline depth as one session command: level 1 collapses all
  groups, intermediate levels expose their matching detail depth, and the last
  level expands all groups. The complete depth change is one undoable mutation.
- Reconcile a fully collapsed row or column selection onto one visible axis
  entry. Undo expands the group without moving that now-visible selection, and
  redo preserves it while collapsing the group again.
- Preserve outlines through native and XLSX save/reopen and reject malformed
  native or SpreadsheetML outline metadata.

### Slice 4F: Worksheet gridline visibility

- Store durable per-sheet `showGridlines` metadata, default legacy worksheets
  to visible gridlines, preserve it through worksheet duplication, and validate
  it in native files.
- Expose a serializable set-gridlines command and checked/enabled toolbar read
  model through session document history so each change is one undoable step.
- Thread the active sheet setting into the renderer frame and suppress only the
  worksheet cell-grid paint pass. Keep document borders, selection overlays,
  headers, freeze dividers, table borders, and print-gridline settings
  independent.
- Add localized View-menu and toolbar controls that dispatch the same semantic
  command and are unavailable while a cell edit is active.
- Cover workbook mutation, legacy/native persistence, worksheet duplication,
  session undo/redo, renderer layering, app DOM behavior, and real-browser
  canvas pixels with deterministic tests.

### Slice 4H: Split Panes

- Treat split-pane enablement and divider ratios as per-user, per-sheet app
  view preferences. Persist them in browser UI storage keyed by worksheet ID,
  but exclude them from workbook/native/XLSX persistence and document history.
  Pane scroll offsets and the active pane remain renderer-runtime state.
- Support horizontal, vertical, and combined splits. The renderer derives pane
  rectangles, divider geometry, clipping, visible windows, header lanes,
  independent row/column scroll lanes, active-pane hit testing, and pane-aware
  canvas and DOM overlay placement.
- Expose localized View-menu commands to toggle either split axis or remove all
  splits. React renders renderer-owned divider models mechanically; a headless
  interaction controller normalizes divider pointer drags, including dragging
  an axis to the edge to remove it.
- Keep one session-owned selection across all panes, paint it in every visible
  pane, and place the cell editor in the active pane. View commands and divider
  drags preserve the current selection, edit value, editor selection, and DOM
  focus.
- Keep durable frozen panes and app-owned split panes mutually exclusive.
  Enabling a split unfreezes the worksheet as one explicit document command;
  applying any freeze clears the active sheet's split preference. The renderer
  also suppresses split geometry whenever frozen rows or columns are present so
  transient ordering cannot create an incoherent frame.
- Cover split geometry, clipping, active-pane overlays, hit testing, independent
  scroll lanes, drag intents, View-menu behavior, focus preservation, local UI
  persistence, frozen-pane coherence, and real-browser interaction with focused
  renderer, interaction, DOM, and Bun.WebView tests.

### Sheet organization

- Duplicate a sheet with its cells, formatting, tables, rules, objects, print
  settings, and supported sheet metadata.
- Reorder sheets by command and drag intent.
- Move or copy a sheet to a chosen position.
- Hide and unhide sheets.
- Add multi-sheet selection only if a concrete workflow justifies its added
  command and interaction complexity.
- Define formula, named-range, chart, PivotTable, and object behavior for copy,
  move, rename, and delete.

### Worksheet organization

- Group and ungroup rows or columns.
- Support nested group levels.
- Expand and collapse groups from renderer-owned controls.
- Preserve groups through structural edits, sort/filter decisions, native
  persistence, printing, and XLSX round trips.

### View controls

- Show or hide worksheet gridlines.
- Show or hide the formula bar and headings as app/view preferences where they
  are not document semantics.
- Add Show Formulas.
- Keep split-pane preferences independent from workbook persistence and
  document undo/redo.
- Add Normal, Page Layout, and Page Break Preview modes through the print
  pagination model.

### Exit criteria

- Sheet duplication and reordering preserve references and workbook objects.
- Hidden sheets remain formula-addressable and can always be recovered through
  an accessible unhide flow.
- Nested groups work with hidden rows/columns and frozen panes.
- View settings have explicit workbook-versus-user persistence rules.
- Renderer and WebView tests cover group controls and page views.

## Milestone 5: Everyday Editing and Data Cleanup

Status: Complete

### Progress

- [x] Slice 5A adds session-owned Sum, Average, Count, Min, and Max formula
  suggestions with safe adjacent row/column inference. Suggested formulas open
  as localized editor previews and share keyboard, toolbar, menu, and command
  finder descriptors without writing the workbook before commit.
- [x] Slice 5B adds workbook-owned Fill Down, Fill Up, Fill Left, Fill Right,
  and typed Fill Series commands with session-owned availability and dialog
  read models, semantic history, shortcuts, menus, command finder, context
  menus, persistence, and real-browser coverage.
- [x] Slice 5C adds workbook-owned blank-cell insertion with shift down/right,
  cell deletion with shift up/left, and Excel-style entire-row/entire-column
  dialog choices, including formula and named-range transforms, durable object
  preservation, one-step history, session dialog read models, shared
  menu/finder/context descriptors, persistence, and real-browser coverage.
- [x] Slice 5D expands Paste Special with transpose, skip blanks,
  values/formulas/formatting/validation-only modes, and add/subtract/multiply/
  divide operations. Formula references translate per transposed destination,
  availability and dialog state are session-owned, the mutation is one
  undo/redo step, and Edit menu, context menu, command finder, persistence,
  DOM, and real-browser paths share the same semantics.
- [x] Slice 5E adds a session-owned Format Painter pointer mode that captures
  formatting, borders, and conditional formats without copying values. The
  toolbar and command finder share one semantic command, destination painting
  is undoable, and Escape reliably cancels the transient mode.
- [x] Slice 5F adds session-owned Text to Columns parsing, preview, destination,
  and overwrite validation. Comma, tab, semicolon, space, and custom delimiters
  support double-, single-, or unquoted fields; the Data menu, toolbar, and
  command finder share the dialog; and one atomic write is undoable, persisted,
  localized, and covered in a real browser.
- [x] Slice 5G generalizes Remove Duplicates to ordinary selected ranges while
  preserving the existing table-aware path. The session owns source and column
  semantics, the workbook compacts only the selected rectangle with translated
  formulas, and toolbar, Data menu, command finder, context menu, localized DOM,
  and real-browser entry points share the same command.
- [x] Slice 5H adds selection-scoped Trim Whitespace for durable literal text.
  It normalizes ordinary ASCII spaces without reparsing text as formulas,
  numbers, booleans, or dates, skips formulas and typed values, and shares one
  undoable session command across the Data menu, toolbar, command finder, and
  cell context menu.
- [x] Slice 5I adds a named-range manager for workbook- and worksheet-scoped
  names with create, edit, delete, reference picking, inspection, and
  navigation. Session-owned validation and command descriptors provide
  one-step undo/redo, while structural edits, native persistence, shared menu
  and command-finder entry points, localized DOM behavior, and Bun.WebView
  coverage complete the slice.

Fill the remaining high-frequency editing gaps after the document model,
printing, validation, and organization foundations exist.

### Formula and fill helpers

- Add AutoSum with Sum, Average, Count, Min, and Max suggestions.
- Infer a safe adjacent range and keep the proposed formula editable before
  commit.
- Add Fill Down, Fill Up, Fill Left, Fill Right, and Fill Series commands.
- Add numeric, date, weekday, month, and text-number series options.
- Add a post-fill options affordance only after the underlying commands are
  stable.

### Slice 5A: AutoSum and formula suggestions

- Expose Sum, Average, Count, Min, and Max as serializable session commands and
  a session read model consumed by the toolbar, Insert menu, command finder,
  and keyboard intent layer.
- For a single active target cell, inspect only immediately adjacent numeric
  runs above and to the left. Stop at the first blank, text, boolean, or error;
  use the longer run and prefer the column on ties. Never include the target
  cell in its own suggestion.
- Start the proposed formula through the existing editor session so the cell
  editor and formula bar show one synchronized, editable preview. Do not write
  provisional formulas into workbook or persistence state.
- Keep the current selection and editing target stable while previewing. Escape
  cancels without history; Enter or the formula-bar accept control commits one
  ordinary cell edit with existing validation, undo, and redo semantics.
- Localize the preview using workbook `locale` and `functionLanguage`, while
  normalizing committed and persisted formula input back to canonical function
  names.
- Use `Alt+=` for the primary Sum suggestion. Keep all five functions available
  from a toolbar split button, the Insert menu, and the command finder through
  the same descriptors.
- Cover inference boundaries, editable and cancelable previews, localization,
  interaction focus, DOM entry points, persistence round trips, undo/redo, and
  a real-browser Bun.WebView flow.

Fill commands and Fill Series intentionally follow as a separate slice after
the formula-suggestion command and preview semantics are stable.

### Slice 5B: Fill Commands and Fill Series

- Expose workbook-owned fill mutations for Down, Up, Left, and Right. Use the
  selection edge opposite the fill direction as the source lane, copy source
  formatting (including cell-owned borders) and validation, reject merged-range
  intersections, and translate mixed relative and absolute formula references
  independently for every destination cell.
- Add numeric, date, weekday, month, and text-number series. Apply direction,
  non-zero step, and optional stop-value controls; skip weekends for weekday
  series with bounded arithmetic, clamp month-end dates, validate generated
  serials, and preserve padded numeric suffixes.
- Keep command availability and the Fill Series dialog read model in session.
  Preserve the current selection, dismiss only transient clipboard overlays,
  and record the entire fill as one semantic document-history operation so
  cell data, table metadata, formatting, and validation undo and redo together.
- Route `Ctrl+D` and `Ctrl+R` through the headless interaction controller.
  Share semantic descriptors across the Edit menu, command finder, and cell
  context menu; keep browser focus restoration and dialog drafts app-side.
- Preserve the existing workbook batch-write path for validation enforcement,
  formula recalculation, table synchronization, persistence, and PivotTable
  write protection. Cover workbook planning and persistence, session history
  and table behavior, interaction shortcuts, DOM entry points, and a persisted
  Bun.WebView flow.
- Keep drag-fill handles and post-fill options outside this slice until the
  command semantics are stable.

### Slice 5C: Insert and Delete Cells

- Insert blank cells by shifting the selected lane down or right, and delete
  cells by shifting the selected lane up or left. Keep cells outside that lane
  fixed and bound all movement to the configured worksheet grid.
- Include Entire row and Entire column in both dialogs. Insert the selected
  height above or selected width to the left; delete the selected height or
  width through the existing whole-axis structural commands.
- Rewrite direct and range formula references across sheets, including mixed
  absolute references, and transform named ranges plus validation and
  conditional-format formula operands with the same structural semantics.
- Move cell-owned formatting and border contributions with cells. Transform
  validation and conditional-format ranges, merges, tables, filters, chart
  references, and persistence-owned document state; reject an edit that would
  tear a rectangular table, merge, filter, or PivotTable source across only
  part of the shifted lane.
- Keep availability and insert/delete dialog read models in session. Preserve
  the selection, dismiss only transient clipboard overlays, and record the
  complete document mutation as one undo/redo operation.
- Share directional mutation descriptors across the cell context menu and the
  command finder, with Edit-menu commands opening app-owned dialogs that
  dispatch those same descriptors.
- Cover all four directions, formula and named-range transforms, durable cell
  artifacts, tables and merges, persistence, session history and availability,
  DOM entry points, and a persisted Bun.WebView flow.

### Slice 5D: Paste Special

- Paste copied cells with optional transpose and skip-blanks transforms across
  values, formulas, formatting, and validation-only modes. Keep column-width
  paste available as the existing axis-specific compatibility option.
- Apply add, subtract, multiply, and divide to durable numeric cell values for
  values/formulas paste. Use spreadsheet error semantics for nonnumeric input
  and division by zero, and keep destination formatting intact.
- Translate relative and mixed formula references from each original source
  coordinate to its transformed destination. Transpose cell-owned borders,
  formatting, conditional-format coverage, and validation coverage with the
  same source-to-target mapping.
- Keep availability, normalized options, range labels, and the serializable
  paste command in a session-owned dialog read model. Keep modal visibility,
  browser focus, and option drafts app-side.
- Record cell writes and durable validation/formatting artifacts as one
  semantic document-history operation, with ordinary workbook recalculation
  and persistence behavior.
- Share the dialog through the Edit menu, command finder, and context-menu
  Paste Special submenu while preserving the existing quick paste modes.
- Cover workbook arithmetic, session transforms and history, formula-reference
  translation, DOM entry points, persistence, and a Bun.WebView flow.
- Defer notes/comments paste until Milestone 6 establishes durable cell notes.

### Cell structure and clipboard

- Insert blank cells with shift down or right.
- Delete cells with shift up or left.
- Keep clipboard payload semantics independent of the browser clipboard's
  plain-text fallback.

### Slice 5E: Format Painter

- Capture formatting, cell-owned borders, and conditional formatting from a
  single selected range without capturing cell inputs or values.
- Use a transient interaction pointer mode for choosing the destination. Tile
  the captured pattern over a rectangular destination, preserve destination
  values and formulas, apply across merged destinations, and consume the
  painter after one successful application.
- Keep the captured payload and availability in session, pointer meaning in
  interaction, canvas cursor feedback in renderer, and DOM focus restoration
  in the app.
- Share the semantic capture command through the toolbar and command finder;
  support Escape cancellation and record the full paint as one undo/redo step.
- Cover formatting and border tiling, conditional-format transforms, merged
  destinations, pointer lifecycle, DOM entry points, and a real-browser flow.

### Slice 5F: Text to Columns

- Split one continuous source column with comma, tab, semicolon, space, or a
  single custom delimiter. Honor doubled double or single quote escapes, allow
  quote handling to be disabled, preserve empty fields, and reject unterminated
  quoted fields without mutating the workbook.
- Keep source semantics, the bounded preview, destination sheet/cell parsing,
  output range, and overwrite conflict detection in a session read model.
  Keep modal visibility, option drafts, localized labels, and DOM focus app-side.
- Default the destination to the source range, permit an existing visible
  worksheet and starting cell, expand the destination sheet as needed, and
  require explicit confirmation before replacing occupied cells outside the
  source range.
- Preserve destination formatting, apply ordinary input parsing and data
  validation, recalculate formulas and dependent objects once, select the
  resulting range, and record the complete mutation as one undo/redo operation.
- Bound the source to 10,000 rows and the output to 100,000 cells. Reject merged
  source or destination ranges and worksheet-overflowing output before commit.
- Share the dialog through the Data menu, toolbar, and command finder. Cover
  quote/delimiter edge cases, cross-sheet destinations, overwrite validation,
  undo/redo, DOM entry points, persistence, and a Bun.WebView flow.

### Data cleanup

### Slice 5G: Generalized Remove Duplicates

- Resolve an active table through the existing table-aware command. Otherwise,
  accept one continuous rectangular selection; expand a single selected cell to
  its current region and capture the resolved sheet/range in the command.
- Let ordinary ranges declare whether the first row contains headers and choose
  one or more comparison columns. Lock header semantics and use durable table
  column names when the source is a table; otherwise derive labels from the
  selected header row with worksheet-column fallbacks.
- Compare calculated cell values, treating case-only text differences as equal
  under the workbook locale while keeping numbers, booleans, errors, and text
  as distinct value kinds. Treat empty strings and blank cells as the same key,
  preserve the first matching row, and evaluate hidden or filtered rows too.
- Compact complete surviving rows upward only inside the resolved rectangle.
  Preserve headers and cell-owned formatting, translate relative formula
  references for moved formulas, clear vacated trailing cells, leave cells
  outside the source untouched, recalculate once, invalidate dependent
  PivotTable sources, and select the compacted result.
- Reject multi-range selections, sources larger than 100,000 cells, missing
  comparison columns, header-only sources, and ordinary ranges intersecting a
  table, merged cells, a spilled formula, or generated PivotTable output before
  mutation. Route table sources through their dedicated structural checks.
- Record a successful compaction as one undo/redo operation. Return successful
  zero-removal results without adding a history entry.
- Share one localized dialog and semantic command through the Data menu, main
  toolbar, command finder, cell context menu, and contextual table toolbar;
  restore grid focus on apply, cancel, outside click, or Escape.
- Cover typed comparison keys, headers, selected columns, formula translation,
  outside-cell isolation, table routing, rejected structured ranges, source
  bounds, no-op history, undo/redo, shared DOM command identities, and a
  Bun.WebView flow.

### Slice 5H: Trim Whitespace

- Capture the active sheet and the exact selected range union in a serializable
  session command. Coalesce overlapping ranges so each cell is visited once,
  include hidden and filtered cells, and reject empty, out-of-grid, generated
  PivotTable, or greater-than-100,000-cell sources before mutation.
- Change durable literal-text cells only. Skip formulas, including formulas
  whose calculated result is text; also skip numbers, dates/times, booleans,
  errors, blanks, and spill projections. A whitespace-only literal becomes a
  blank cell rather than an empty-string formula result.
- Define whitespace narrowly and predictably: remove leading and trailing
  ordinary ASCII spaces (`U+0020`) and collapse each internal run of two or more
  ordinary spaces to one. Preserve tabs, line breaks, non-breaking spaces, and
  every other Unicode character so multiline and intentionally non-breaking
  content is not silently rewritten.
- Preserve the literal-text value kind even when normalized text looks like a
  formula, number, boolean, or date. Preserve cell formatting, validation,
  table membership and header synchronization, conditional-format coverage,
  and cells outside the captured selection; recalculate dependents and
  invalidate dependent PivotTable sources through the ordinary workbook batch
  path.
- Validate and commit the complete cleanup atomically. A successful change is
  one document-history operation; a zero-change result is successful without a
  history entry; a validation or protected-output rejection leaves every cell
  unchanged. Keep the selection stable and dismiss only transient clipboard
  overlays.
- Share the captured command descriptor and localized label through the Data
  menu, main/compact toolbar, command finder, and cell context menu. Disable it
  while editing or when the captured selection is invalid, restore grid focus
  after app entry points, and expose changed/scanned cell counts in the session
  result for host feedback and tests.
- Cover ASCII-space boundaries, preserved Unicode whitespace, formula and typed
  value isolation, formula-like and numeric-looking literal text, multi-range
  deduplication, selection bounds, validation rejection, table behavior,
  dependent recalculation, no-op history, undo/redo, shared DOM command
  identities, localization, persistence, and a Bun.WebView flow.

### Slice 5I: Named Range Manager

- Create, edit, and delete workbook- and worksheet-scoped names through a
  session-owned read model and serializable commands.
- Validate names, scope collisions, target sheets, and bounded A1 references
  without asking React to parse spreadsheet meaning.
- Pick a cross-sheet reference from the grid, inspect generated names without
  mutating them, and navigate to any valid target through the shared command.
- Rewrite resolving formula, validation, conditional-format, table, and chart
  consumers when a name changes, and preserve definitions through structural
  edits and native/XLSX round trips.
- Share Data-menu and command-finder entry points and cover localized DOM,
  undo/redo, persistence, and a real-browser flow.

Notes/comments paste remains in Milestone 6 with the durable cell-note model.

### Exit criteria

- Every mutation is undoable as one semantic operation.
- Formula references and dependent workbook objects transform correctly.
- Large selections have bounded, tested behavior.
- Keyboard, toolbar/menu, command-finder, and context-menu entry points share
  commands rather than duplicate logic.

## Milestone 6: Links, Notes, Protection, and Auditing

Status: Intentionally Deferred after Slice 6A

Add safe workbook communication and inspection features without prematurely
committing to a full cloud-collaboration model.

Slice 6A is complete. The remaining Milestone 6 product scope—local note and
comment productization, protection enforcement, and formula-auditing UI—is
intentionally deferred. The sections below retain the intended boundaries and
the durable foundation already implemented, but they are not active delivery
work.

### Progress

- [x] Durable hyperlink, legacy-note, threaded-comment, and worksheet/cell
  protection metadata now survive structural edits, native persistence, and
  the documented canonical XLSX interchange boundary.
- [x] Slice 6A productizes hyperlinks through session commands, rendering,
  authoring, explicit activation, clipboard behavior, and safe app-host effects.

### Slice 6A: Hyperlink Authoring and Safe Activation

- Support URL, email, sheet, cell-range, and named-range links.
- Keep link target and display text distinct.
- Make activation an explicit user gesture; editing and selecting the cell must
  remain possible.
- Define safe URL handling in the app host.
- Add workbook-owned set/remove mutations and session-owned read models plus
  serializable create, update, remove, and activate commands. Authoring one
  active cell is the v1 boundary, and each successful change is one undo/redo
  operation.
- Share Insert-menu, `Ctrl`/`Cmd+K`, command-finder, and cell-context entry
  points. React owns only modal state, transient drafts, focus, and external URL
  effects.
- Let renderer and interaction own hyperlink styling, pane-aware hit testing,
  and activation-versus-selection intent. Internal targets navigate through
  session; external targets allow only explicit supported protocols before the
  app opens them.
- Preserve hyperlinks through ordinary copy/cut/paste while values-, formulas-,
  validation-, and formatting-only paste omit them. Printed output preserves
  visible linked text and styling without promising clickable PDF annotations.
- Cover mutations and history, internal-target resolution, unsafe-protocol
  rejection, rendering and input intent, native/XLSX round trips, localized DOM
  behavior, keyboard access, and a Bun.WebView flow.
- Keep the `HYPERLINK()` formula function, drawing/object hyperlinks, external
  clipboard HTML metadata, and clickable-PDF annotations outside this slice.

The durable foundation already covers external, worksheet-range, and
named-range targets with distinct display/tooltip metadata. Structural target
updates and native/XLSX round trips are tested.

### Notes and comments

- Add single-author cell notes as durable workbook metadata first.
- Add note indicators, hover/read models, editing commands, copy/paste, print,
  and XLSX mapping.
- Keep threaded-comment authoring, assignments, reactions, notifications, and
  live presence as a later collaborative-service track.
- Enable Comments in Go To Special when the durable note/comment model exists.

Durable single-author `{ author, text }` note metadata, native persistence,
structural row/column behavior, and workbook-owned legacy XLSX comments/VML
interchange are complete. A separate durable threaded-comment model and Office
2019 person/thread interchange now preserve participants, replies, mentions,
timestamps, and resolved state without flattening them into notes. Session
authoring/history, note and thread indicators/read models, copy/paste, print,
Go To Special, assignments, reactions, notifications, and presence remain in
the product/collaboration track.

### Protection

- Add locked/unlocked cell metadata and protected sheet/range policies.
- Support warning-only and enforced editing restrictions.
- Let session command availability explain why an operation is blocked.
- Define allowed operations for selection, formatting, sorting, filtering,
  structural edits, objects, and PivotTables.
- Treat protection as edit-safety, not encryption or a security boundary.
- Add password-based compatibility only if it can be implemented without
  pretending to provide file security.

Workbook-owned worksheet policies, positive operation permissions, cell
locked/hidden-formula styles, passwordless editable ranges, and compatibility
verifier metadata now survive native persistence, worksheet duplication,
structural edits, and canonical XLSX round trips. Generated output passes the
Microsoft Open XML SDK and LibreOffice resave gates. Identity security
descriptors remain unsupported, and session command availability plus actual
warning/enforcement behavior are still pending; the current engine preserves
the policy without claiming that it blocks edits or secures the file.

### Formula auditing

- Add direct precedents and dependents from the dependency graph.
- Add trace overlays as renderer view models.
- Add formula-error navigation and useful Go To Special targets.
- Enable objects, conditional formats, precedents, dependents, and other Go To
  Special entries only when their semantic queries are complete.

### Exit criteria

- Links, notes, and protection survive copy/paste, structural edits, native
  persistence, printing, and XLSX round trips.
- Blocked commands are deterministic and explainable.
- Formula trace overlays never require React to inspect the dependency graph.
- Threaded collaboration remains cleanly separable from local notes.

## Milestone 7: Interoperability and Product Hardening

Status: Intentionally Deferred, except for the bounded release gate

Turn the implemented feature set into a dependable product baseline.

This milestone is intentionally deferred. The deliverables below remain the
intended hardening boundary, but they are not active delivery work.

A bounded release gate now protects the completed everyday foundation without
reactivating this broader milestone. It covers the full build and test suite,
package boundaries, production bundle ceilings, a native-format golden file,
and a real-browser create/open/edit/validate/print/save/reopen workflow. See
the [Release Hardening Gate](./release-hardening-gate.md).

### Deliverables

- Maintain a living Excel/Google Sheets compatibility matrix for the features
  in this roadmap.
- Add golden native-file and XLSX round-trip fixtures.
- Add print-layout regression fixtures for common paper sizes and scales.
- Add accessibility coverage for menus, dialogs, dropdowns, group controls,
  print preview, and status summaries.
- Add narrow-window and keyboard-only acceptance scenarios.
- Add large-workbook performance budgets for status summaries, validation,
  pagination, grouping, import/export, and print preview.
- Add migration tests whenever durable document types change.
- Add user-visible recovery and compatibility warnings.
- Review every implemented feature for localization boundaries and English/
  French presentation coverage.

### Exit criteria

- The Foundation Gate is complete.
- `npm run check` passes for every boundary-touching slice.
- Focused package tests and app tests are green.
- The common WebView acceptance suite covers create/open/edit/validate/print/
  save/reopen as one coherent workflow.
- Known compatibility gaps are documented rather than discovered through data
  loss.

## Suggested Build Sequence

1. Milestone 0: Command Shell and Status Bar
2. Milestone 1, Slice 1A: Basic Printing and Preview
3. Milestone 2, Slice 2A: Native Workbook Files
4. Milestone 1, Slices 1B-1C: Page Semantics and Complete Content
5. Milestone 2, Slice 2B: XLSX Baseline
6. Milestone 3: Data Validation, Dropdowns, and Checkboxes
7. Milestone 4: Sheet Organization and Worksheet Views
8. Milestone 5: Everyday Editing and Data Cleanup
9. Milestone 6, Slice 6A: Hyperlink Authoring and Safe Activation (remaining
   Milestone 6 scope intentionally deferred)
10. Bounded release-hardening gate (complete; broader Milestone 7 intentionally
    deferred)

Current state as of 2026-08-20: Milestones 0-5, the Foundation Gate, and Slice
6A are complete. A bounded release gate protects that baseline. The rest of
Milestone 6 and the broader Milestone 7 backlog are intentionally deferred. No
subsequent milestone is currently scheduled.

Printing and native files may progress in parallel after their shared durable
settings model is agreed, but each slice should remain independently shippable.

## Dependency Map

```mermaid
flowchart LR
  M0["M0 Commands and status"] --> M1["M1 Printing"]
  M0 --> M2["M2 Portable files"]
  M1 --> M4["M4 Page views"]
  M2 --> M3["M3 Validation"]
  M2 --> M4
  M3 --> M5["M5 Editing and cleanup"]
  M3 --> M6["M6 Links, notes, protection, audit"]
  M4 --> M5
  M1 --> M7["M7 Hardening"]
  M2 --> M7
  M3 --> M7
  M4 --> M7
  M5 --> M7
  M6 --> M7
  M7 --> G["Foundation Gate complete"]
```

## Definition of Done for a Feature Slice

Every slice that changes spreadsheet meaning should answer all applicable
questions before it is marked complete:

- **Durability:** Is the model persisted, versioned, migrated, and cloned?
- **Commands:** Is the mutation owned by workbook/session and undoable as one
  semantic operation?
- **Read models:** Can React render the feature without deriving spreadsheet
  meaning?
- **Geometry:** If placement or hit testing is involved, is it renderer-owned?
- **Structural edits:** What happens on insert/delete/move/sort/fill/copy?
- **References:** What happens on sheet/table/range/name changes?
- **Interop:** What survives native, XLSX, CSV/TSV, and print output?
- **Localization:** Which parts use locale, function language, or display
  language?
- **Accessibility:** Is the complete flow keyboard and screen-reader usable?
- **Responsiveness:** Is the feature discoverable on narrow and wide layouts?
- **Errors:** Are failure and unsupported states structured and user-visible?
- **Performance:** Is large-selection or large-workbook behavior bounded?
- **Validation:** Are package tests, app tests, boundary checks, and WebView
  smoke checks present at the correct layers?

## Validation Matrix

- Workbook persistence, print settings, validation rules, protection,
  structural transforms, and file adapters: `packages/workbook` tests.
- Session summaries, commands, availability, dialogs/read models, and history:
  `packages/session/src/__tests__/`.
- Keyboard/pointer intent normalization: `packages/interaction` tests.
- Pagination, page breaks, overlay placement, group controls, and hit testing:
  `packages/renderer/src/__tests__/`.
- React menus, dialogs, focus, browser file effects, and status preferences:
  `apps/msheet/src/ui/__tests__/`.
- Real-browser print preview, dropdown, grouping, file round-trip, and
  responsive behavior: repo-local Bun.WebView tests.
- Boundary-touching slices: focused tests plus `npm run check` and relevant
  package builds.

## Explicitly Deferred

These features are valuable but are not required for the Foundation Gate:

- Remaining Milestone 6 productization after Slice 6A: local note/comment
  authoring and inspection, protection enforcement, and formula-auditing UI.
  Their existing durable metadata and interchange foundations remain
  supported.
- Milestone 7 interoperability and product hardening.
- Real-time multi-user editing and presence.
- Threaded-comment authoring UI/services, assignments, reactions,
  notifications, and presence. Durable thread metadata and XLSX interchange
  are supported.
- Cloud storage, sharing permissions, and server-backed version history.
- Macros, VBA, Apps Script, Office Scripts, and add-in ecosystems.
- External data connections, Power Query, and linked cloud data types.
- Workbook encryption and file-level access control.
- Every printer-driver-specific desktop option.
- Perfect round-trip preservation of every unsupported XLSX feature.
- Solver, scenarios, goal seek, and advanced what-if analysis.
- Forms, advanced controls, and automation-oriented widgets.

Deferral means these features should not distort the architecture of the common
workflows. It does not mean the durable models should make them impossible.

## Open Product Decisions

- Should the menu shell follow an Excel-like ribbon grouping, a Google
  Sheets-like menu row, or a compact hybrid?
- What is the native file extension and MIME type?
- Is the workbook name stored inside the native envelope, treated only as host
  file metadata, or both with an explicit precedence rule?
- Should local autosave retain one recovery snapshot or a bounded recovery
  history?
- Which print settings belong to each sheet versus the current print job?
- Should PDF generation rely on browser print output first or a deterministic
  export renderer from the start?
- Which sheet objects must be printable for Printing v1?
- How should hidden and filtered rows affect status summaries and print output?
- Should status-bar visibility preferences follow the browser profile or the
  current device only?
- Should validation checkboxes use booleans by default or configurable cell
  values from the first release?
- Which protection behaviors are required without an identity/permissions
  service?

## Reference Links

- [Excel status bar options - Microsoft Support](https://support.microsoft.com/en-US/Excel/excel-status-bar-options)
- [See the sum and average - Google Docs Editors Help](https://support.google.com/docs/answer/66032?hl=en-GB)
- [Quick start: Print a worksheet - Microsoft Support](https://support.microsoft.com/en-us/excel/quick-start-print-a-worksheet)
- [Page Setup - Microsoft Support](https://support.microsoft.com/en-us/excel/page-setup)
- [Print from Google Sheets - Google Docs Editors Help](https://support.google.com/docs/answer/7663148?hl=en)
- [Apply data validation to cells - Microsoft Support](https://support.microsoft.com/en-US/Excel/get-started/apply-data-validation-to-cells)
- [Insert smart chips in Google Sheets - Google Docs Editors Help](https://support.google.com/docs/answer/12319513?hl=en)
- [Protect a worksheet - Microsoft Support](https://support.microsoft.com/en-us/excel/protect-a-worksheet)
- [Protect, hide and edit sheets - Google Docs Editors Help](https://support.google.com/docs/answer/1218656?hl=en-GB)
- [Freeze, group, hide or merge rows and columns - Google Docs Editors Help](https://support.google.com/docs/answer/9060449?hl=en-GB)
