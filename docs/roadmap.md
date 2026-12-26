# Product roadmap

Consolidated from the everyday-spreadsheet, PivotTable and charts roadmaps
(last updated 2026-08-20; each was 80-110KB with per-slice progress logs). Those
files are in git history. This file keeps product intent, standing rules, what
is done, and what remains open. Package names in the old roadmaps predate the
runtime rewrite: `packages/workbook` is now `packages/workbook-runtime`.

## North star

`msheet` should feel complete for ordinary spreadsheet work: create/open,
enter and organize, inspect and validate, save and exchange, print or export,
reopen without losing meaning. Not a clone of every Excel/Sheets feature.

## Standing rules

1. Ship complete vertical slices (model, session, persistence, undo/redo and
   structural-edit semantics) — never a button with undefined semantics.
2. Durable model is separate from browser effects (file pickers, downloads,
   print, clipboard, focus stay app-side).
3. Printing paginates workbook content from print settings; it is not a viewport
   screenshot.
4. React never derives spreadsheet meaning or geometry; session owns semantics,
   renderer owns geometry (see `/AGENTS.md`).
5. Preserve workbook meaning across copy/paste, fill, sort, row/column edits,
   sheet operations, persistence and file round trips.
6. Keep `locale`, `functionLanguage` and `displayLanguage` separate.
7. Menus, toolbar, context menus, shortcuts and the command finder dispatch the
   same command descriptors.
8. A milestone is done only when its exit criteria pass at the owning layers.

## Financial calendar follow-up

COUPDAYS basis 1 retains an unexplained Excel quirk: 107/642 EOM grid rows
diverge from the forward clamped-period rule (plus four targeted rows, 111
total). For settlement 2023-05-30, maturity 2024-11-30, frequency 2, Excel
gives 182 and msheet 181. Retain the pinned rule rather than fitting exceptions.

COUPDAYSNC basis 0 has one targeted residual: settlement 2023-03-10, maturity
2024-02-28, frequency 2 gives Excel 168 versus msheet 170. Retain the canonical
period-minus-accrued-days rule.

The tests retain 112 known divergences: 111 COUPDAYS and one COUPDAYSNC.

## Workbook color picker polish (deferred)

- Display common Excel half-tints without exposing the serialized floating-point
  value; retain raw tint identity unchanged.
- Shorten the inherited/theme color label.
- Improve Reset discoverability in the narrow French picker. Native End and
  scrolling already reach Reset; this is presentation polish.
- Follow up on theme-aware implicit hyperlink styling with future themes/named
  styles work; implicit manual and formula links currently keep concrete blue.

## Persistence reliability (M1, done 2026-10-12)

Closed by the owner without the L3 milestone run (full webview suite, the
1500-seed harness and gates passed; only harness seed 687 remains, see M2). Run
`npm run test:milestone` before a release.

Owner decisions, 2026-10-09:
- Anything that can be saved can be reopened; resource limits surface while
  editing, never as an unopenable save. Tested target: 1M filled cells built by
  ordinary edits save and reopen with identical content, within the 64 MiB native
  file cap (compact native encoding). Browser time/memory budgets follow in M3.
- When saved results disagree with recomputation on open, recompute the whole
  derived chain and open silently, like Excel (owner, 2026-10-10; replaces the
  earlier "warn with the count"). The runtime still reports the differences for
  tests and diagnostics; formulas over a limit show `#CALC!`. Opening alone never
  rewrites the stored file; recomputed results persist with the next edit.
- Opening a file whose filters and auto-refresh PivotTables never settle is
  refused with a specific error (startup recovery keeps the stored copy).
- A formula that exceeds a calculation limit while a workbook is opened does not
  reject the file: that cell shows a resource error and is counted in the same
  warning, so raising or lowering limits never makes a save unopenable.
  Structurally invalid files are still rejected.
- Saves carry a calculation-semantics stamp, required in native files (owner,
  2026-10-11; replaces "optional"). A file from an older or newer engine opens
  with the same silent recompute; its saved spill claims still decide collisions.
- An unopenable autosave must not block the app: offer a new workbook while
  keeping (and offering to download) the stored copy.

Owner decisions, 2026-10-11 (after the S4 review):
- A live edit that makes one cell formula exceed a calculation limit shows
  `#CALC!` in that cell, as opening does; only work outside one cell formula's
  own budget refuses the command (Excel never refuses an edit for cost). Decide
  the persisted shape before the compact native encoding.
- **Done:** live `#CALC!`, per-formula limits and strict reload agreement. Persisted
  shape: an ordinary `#CALC!` error value, no marker; it is re-derived on load.
- Limits outside one cell formula that still reject a load (one PivotTable
  calculation, `maxDependencyEdges`, defined-name
  and GETPIVOTDATA resolution, and `maxDynamicDepth` including
  its evaluation-order dependence) stay a documented gap until M3.
- Native capacity (compact encoding): 1M typical-mix cells and 500k all-formula
  cells must save and reopen within the caps at the default heap (owner,
  2026-10-11, after measurement); all-formula 1M moves to M3 memory work. Large non-cell
  payloads (manual Pivot source snapshots, automatic row heights) are out of M1
  scope; a save over the cap fails visibly and the edit stays committed.
- Native files are columnar JSON compressed with gzip (owner, 2026-10-11),
  stored as bytes; reading enforces a decompressed-size cap as well as the file cap.
- Browser persistence requires IndexedDB; the localStorage fallback is removed
  and the app refuses to start without IndexedDB (owner, 2026-10-11).
- An edit is never refused because its formulas cost too much in total; only
  each cell formula has a limit. Long recalculations are M3 work (time budget
  and cancel), not refusals.

Owner decisions, 2026-10-10 (spill recalculation; Excel 16.113.3 probed):
- Live results always equal what a reload recomputes, independent of edit order.
- Spill collisions follow Excel: a spill already showing keeps its cells and a
  newcomer shows `#SPILL!`. Between two newcomers the upper-left anchor wins
  (Excel uses unsaved edit order there; documented divergence). Native saves
  carry the active spill claims; XLSX import does not read Excel's yet.
- A circular formula keeps its spill geometry, as in Excel, but every cell of
  it shows `#CYCLE!` instead of Excel's order-dependent 0/stale values.


## M2: silent Excel divergences and bundle headroom (done 2026-10-12)

Fix answers that are plausibly wrong without any visible error before adding
formula breadth: a typed error literal such as `#N/A` must be stored as an
error, not text; implicit intersection on XLSX import (probe Excel first); the
remaining live-versus-reload spill case (harness seed 687). Make bundle room
(code-splitting) before breadth, since the bundle sits at ~99% of its ceilings.
Remaining reference-language breadth stays separate from M3. Bounded explicit `@` supports selected reference reads across names/IF/LET/LAMBDA and live spills. Eager fallback reference functions and Excel-edited legacy-import limits remain documented in [known gaps](known-gaps.md#implicit-intersection-bounded-authoring-and-exchange).
`LET` and dynamic spill references `A1#` now use the interpreter and existing
compiler fallback; see the current capability limits in [known gaps](known-gaps.md#dynamic-spill-references-authoring-and-exchange).

Owner decisions, 2026-10-12:
- XLSX implicit intersection: export marks formulas that need dynamic-array
  evaluation the way Excel does, so Excel computes what msheet shows; import
  compares recomputed results with the file's cached values and reports how many
  formulas compute differently than the results saved in the file (neutral
  wording, owner). Export marks every formula as a dynamic-array formula (Excel
  2019 and older show braces; revisit with `@`). Explicit `@` now exchanges through `_xlfn.SINGLE`; inference for legacy formulas that omit it remains separate.
- Bundle budget (revised 2026-10-12 after measurement): replace the 960k total-gzip
  ceiling with a before-grid-usable gzip ceiling of 820k (entry plus the workspace
  and its static dependencies; measured 778k) and an all-chunks ceiling of 1,050k
  (measured 949k); keep the largest-chunk ceilings (400k gzip / 1.5 MB raw) and
  split the runtime chunk when it nears them. Lazy formula packs were dropped as a
  goal: a workbook needs them before the grid is usable.

## M3: performance and memory (next, owner 2026-10-12)

Modest path with a measurement gate; no worker migration now (staff assessment:
a runtime+session worker is rewrite-sized, does not speed up opening, and likely
shares the tab's memory limit). Order:
1. Measure in a real browser: preparations per open path (file import is believed
   to prepare 4 times, reopen 2), time and peak heap per phase, the longest
   main-thread task, whether a worker shares the tab's memory cap, and what
   dominates bytes per cell.
2. Prepare once (validate exactly once inside the session load; no trusted-input
   or prepared-state handle), and open cooperatively with progress and Cancel.
3. Profile the single pass and reduce bytes per cell (all-formula 1M needs ~2x less).
4. Revisit a worker only if the longest blocking phase cannot be bounded or the
   measurements show isolation buys memory or crash survival.

## UI shell cleanup (owner 2026-10-21)

**Done 2026-10-27** (owner sign-off on both screenshot passes). Follow-ups are
listed at the end of this section.

Bring the chrome in line with [ui-shell.md](ui-shell.md). Each slice is one
reviewed T2 change (slice 1 is T1); slices 1-10 change no visible design
except where a slice says so. Each migration slice lowers the `check:ui`
baseline. The owner approves this list before slice 1.
1. Tokens and one layer scale set to today's values; `check:ui` with its
   baseline.
2. Kit core: Button, IconButton, Field and inputs, InlineError, one language
   provider (remove the per-feature copies), dev kit gallery.
3. One surface state (modal, panel, card) replacing per-dialog open flags; a
   second modal or a modal opened from a panel is rejected; Escape closes the
   top surface.
4. ModalDialog and `useFocusScope`, `useSessionSubmit`; migrate half of the
   modals.
5. Migrate the remaining modals; no hand-written backdrops remain.
6. Popover, Menu and one placement function replace `<details>` menus and the
   other positioning code; overflow holds only collapsed toolbar groups, and
   every command that leaves it is in the menu bar.
7. Shortcut table keyed by command id; menu labels derive from it; Ctrl+Z from a
   panel control undoes.
8. PanelShell, `useCommitField` and `useOwnedDraft`; migrate chart, slicer,
   conditional formatting and pivot panels; one pivot measure format control;
   a table design panel replaces the table controls popup.
   Each migrated panel has a test that undo restores the exact prior version.
9. ReferenceField on one session picking API; migrate data validation, named
   ranges, chart and conditional formatting; replace the plain range inputs
   (pivot source and placement, create PivotTable, Text to Columns
   destination). Visible: every range input can pick from the grid.
10. Shared format controls (font, size, wrap, alignment) from session option
    read models, used by toolbar and conditional formatting;
    SheetObjectFrame and `usePointerGesture`.
11. Visual pass: blue accent only, type scale, message area, save state in the
    header (owner screenshot sign-off).
12. Session-resolved dialog skip for whole-row/column insert/delete; Fill Series
    inference (probe Excel's defaults first).
13. Header detection and expand-to-region for Create Table and Remove
    Duplicates; delimiter sniffing with preview (probe Excel's header rule).
14. Pivot: recommended initial layout, check-by-type field list, 2x2 areas.
15. Data validation and the named-range manager move to Draft + Save inspector
    panels; [named-range-manager.md](named-range-manager.md) is rewritten in the
    same commit.

A temporary bundle allowance covered the plan. On 2026-10-27 the owner approved
the final measured numbers as the new base and the allowance was removed
(scripts/check-build-budgets.mjs).

Follow-ups:
- win back before-grid bytes by lazy-loading rarely used dialogs;
- a session `valueKind` on the named-range read model, so the panel stops
  matching the `{...}` string;
- retire the pivot insertion `"automatic"` placement kept for test fixtures;
- the filter toolbar button's pressed state is per sheet, not per region;
- Text to Columns allows another sheet as the destination, which Excel
  rejects (kept);
- chart category styles are keyed by category line only on charts with a
  source; sourceless charts (imports without a reconstructable source, converted
  tables) and PivotCharts stay positional, so edits inside their explicit vectors or
  a Pivot reorder can still retarget slice colors; legacy chart-wide
  `seriesStyles` on inferred series has the same positional shape;
- font sizes have no half points;
- flaky: webview smoke-validation-rules "keeps range and named-range
  validation dropdowns live" fails about 1 in 10 on a cold dev server (empty
  validation source, missing rule, or an empty dropdown); cause unknown;
- flaky: workbook-runtime timeouts at 5 s under heavy load (spill-cycle-order,
  table-resize-sequences, whole-column-references, the legacy-parity files,
  cell-shift-projection); they pass alone;
- flaky: app WorkbookPivotTablePanel.dom "moves area items by keyboard through
  their options menu, within and between areas" lands focus on the wrong
  button under load; it passes alone;
- flaky: app WorkbookWorkspace.*.dom tests (lazy-surfaces, pivot, charts,
  conditional-formatting) hit the 5 s timeout under full verify:change load, a
  different set each run (seen 2026-12-18); they pass with --maxWorkers=1;
- flaky: webview smoke-workbook-shell failed once in a full sequential smoke
  run and passed alone (10/10, seen 2026-12-20); cause unknown.

Separate features, not part of this cleanup: double-click drill-down on pivot
values (T3: creates a sheet), data validation "apply to all cells with the same
settings", and formula assist in FormulaField outside the formula bar.

## Excel-parity follow-ups (open, recorded 2026-12-26)

Left over from the XLSX real-file parity work (owner benchmark workbook,
2026-10-28 to 2026-12-22). Each line is a candidate slice; "unprobed" means the
Excel behaviour has not been checked against Excel itself.

Print and cell text layout:
- a multi-line numeric display with one overwide line: print moves the whole
  box to the left, the grid moves only that line (span and paint also disagree);
- merged cells without a wrap style: print defaults to clip, the grid to overflow;
- unindented right-aligned or centred merges split across print pages anchor to
  each page's fragment, not the full merge (right-indented ones already use the
  full merge); data bars on a right-indented merge split into disjoint column
  groups are sized per group;
- automatic row height and column auto-fit reserve no conditional-format icon slot;
- the cell editor overlay shows no indent;
- unprobed: indent with General or centre alignment (msheet keeps General text
  indented from the left, General numbers and centre unindented);
- HYPERLINK() cells print without link styling;
- rich text: adjacent same-style segments are not merged; fractional font sizes
  round; run attributes beating CF/table/pivot styles is unprobed; blank-line
  height fallback in rich cells; superscript underline position vs Excel; rich
  layout cache churn for very large rich cells;
- whole-workbook print can exceed the 50k print cell limit on large real files.

Dates, number formats and locale:
- fr-FR short-date padding and fr-FR Text to Columns comma handling;
- the XLSX reader rejects t="d" 1900-02-29 (also in chart caches); out-of-range
  literal dates show nothing where Excel shows ####; epoch spelling for serials
  below 61 (12/31/1899 vs Excel 1/1/1900);
- owner question: should the "Date time" menu entry become built-in format 22;
- built-in number formats 5-8, 41-44 and 48 are not mapped; custom pivot measure
  dates export as General;
- status-bar and pivot sums keep the near-zero residue that SUM now snaps (unprobed).

Formulas:
- value-array broadcasting, serials 1-60 leap-day handling, AND/OR/ISBLANK in
  array conditions;
- relative references in CF rules that run past the last row wrap in Excel and
  give #REF! in msheet;
- the implicit-intersection import warning is noisy.

Data tools:
- filters: display-text value matching; Clear on a table whose criteria were all
  dropped should unhide rows (Excel does); CF-colour filters on mixed cells;
  date-group menu: overlay keys not re-synced, year/month groups rewritten as
  days on a changed apply, `[$-F800]` renders empty; msheet re-settles live
  filters after sort/paste (Excel waits for Reapply); large one-of filters hit
  the calculation limit;
- sort: unprobed whether Excel sorts hidden rows under an active AutoFilter;
- Find ignores selectLockedCells:false and searches hidden-formula cells on
  protected sheets (unprobed); a move-only Replace reports "0 replaced";
- data validation: Excel may reject 2-D list sources that msheet accepts
  (unprobed); explicit list ranges stay fixed where Excel moves them.

Editing, fill and view:
- inserted rows should copy the row above's formats (Excel); custom-height rows
  do not auto-grow; defaultColWidth and font-derived standard height;
- fill: drag counting "Item 1" and text-number series crossing zero (owner
  questions); Ctrl+D single-cell copy-from-above; the Fill Series dialog
  directions show no disabled reasons;
- Paste Special Values precision (=1/3 shown 0.00 pastes 0.33);
- context menus: disabled items show no reason; distinct note/fill icons;
- zoom: a Zoom-to dialog with presets; Ctrl/Cmd+wheel; one source for the
  history-transparent revision base (derived in four places);
- sheets with row/column headers hidden (showRowColHeaders=0) are not honoured;
- drawing shapes and links in imported files are not shown.

Known failing tests (not flakes): webview smoke delimited-import,
formula-hyperlink and LET fail since the open/save milestone (their Save As
helper); webview context-menu `source` assertion, Go to special/visible cells,
runtime-release keyboard menus insert rows, decimal-comma (frozen) paste and two
replacement-editor header-hit tests fail at HEAD.

## Everyday spreadsheet foundation

**Done:** command shell and status bar; printing and page setup; native files and
XLSX baseline; data validation, dropdowns, checkboxes; sheet organization and
worksheet views; everyday editing and data cleanup. A bounded release gate
protects this foundation ([release-hardening-gate.md](release-hardening-gate.md)).

**Deliberately deferred:**
- Links/notes/protection/auditing: hyperlinks and ordinary cell-note UI are
  productized; see the [bounded note contract](known-gaps.md#ordinary-cell-notes).
  Threaded-comment collaboration and formula-auditing UI remain separate work.
  Passwordless protection authoring is supported through Protect/Unprotect Sheet,
  selected-cell locking and twelve enforced permission controls; see the
  [protection boundaries](known-gaps.md#passwordless-worksheet-protection).
  Password creation/verification, editable-range administration, protected
  Filter by Cell/filter removal, selection restrictions and scenarios remain separate.
- Broader hardening: living compatibility matrix, accessibility coverage for
  menus/dialogs/print preview, narrow-window and keyboard-only acceptance,
  large-workbook budgets for status/validation/pagination/grouping/import/export,
  user-visible recovery warnings, English/French coverage review.

## PivotTables

**Done (milestones 0-6):** headless kernel; durable definition and protected
generated region; first user-facing pivot; everyday Excel analysis; grouping and
value calculations; spreadsheet/exploration integration (GETPIVOTDATA etc.);
shared sources, slicers and timelines.

**Invariants to preserve:**
- The definition is durable; the result is derived (local sources may rederive on
  load; keep the source/cache abstraction explicit).
- The result is a protected generated region: participates in cell resolution,
  has semantic roles, rejects direct edits, grows/shrinks atomically, detects
  collisions before replacing, is distinct from spill cells.
- Stable ids (pivot/source/field/measure) — never labels. Header rename must not
  create a different field.
- Refresh is atomic: on source error or collision keep the previous valid result.
- Aggregation is layout-independent (member trees → totals → layout).
- `displayLanguage` never reaches workbook/session/renderer/persistence.

**Open (milestone 7, not started; needs its own roadmap first):** multiple
related tables and relationships, distinct count, model measures, external
connections, async refresh lifecycle, persisted caches, advanced Excel
definition/cache import-export (calculated/OLAP sources, grouped item-selection
filters, explicit date bounds, sub-day grouping remain unsupported). Power Pivot,
DAX, Power BI, cube functions, DB credential management are out of scope absent
a separate product decision.

## Charts

**Done:** floating sheet-object foundation; range-bound charts; data-bound
editing; everyday Excel editing parity; combo and secondary-axis charts; Bubble
v1; durable PivotCharts with native OOXML binding.

**Open, in priority order:**
- Advanced types: histogram, Pareto, waterfall, funnel, box-and-whisker, radar,
  stock, treemap, sunburst. Late/likely out: surface, 3D, map, templates, chart
  sheets.
- Analysis: trendlines (incl. moving average, R²), error bars, log axes, date
  axes, fuller blank-cell handling, per-point formatting/label overrides.
- Sparklines as a sibling track (cell-format/renderer concern, not a sheet
  object): line, column, win/loss, high/low/first/last/negative markers.
- Unresolved product decisions: how hidden/filtered rows affect chart data;
  formatted vs raw values as chart source; theme colors vs separate chart
  palette; chart/frozen-pane overlap; print/export of chart objects.

Bubble resolution rules live in [bubble-chart-contract.md](bubble-chart-contract.md).
