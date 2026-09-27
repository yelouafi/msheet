# Legacy session retirement

Performance optimization is deferred. Retain current product behavior and ownership
while removing the old session composition and its workbook dependency.

At increment 662, the import parser found 46 non-test session files referring to
`@msheet/workbook`, eight with value bindings. `SpreadsheetSession` remains in the
public root. The separate runtime entry serves the current production app.

## Increment 663 — fill contract migration

Captured the original eight declarations and file hash in
`workbook-legacy-session-fill-test-baseline.json`. Replaced `fill-session.test.ts`
with `workbook-fill-retirement.test.ts`, which throws if the old workbook or
SpreadsheetSession implementation is loaded.

Each old scenario has a corresponding current-session test:

- Direction availability in a two-dimensional range; dispatch the emitted command,
  fill the final cell, and preserve selection.
- Absolute-reference formula fill with a single history entry and restored values.
- Date-derived dialog defaults and weekday series stopped at 2026-08-18, retaining
  the original 46251/46252 expected serial values and blank following cell.
- Disabled single-cell, edited, and merged selections. The old boolean `false` for
  single-cell fill maps to `unchanged`, with exact snapshot identity. Editing and
  merged fills reject.
- Border-only fill copies the red top border and clears the prior blue right border.
- Table fill calculates the final value 8, preserves its table range, and records
  one history entry.
- Invalid source validation rejects filling without changing document or history,
  preserving the destination East rule and blue dashed left border.
- Successful validation copy replaces Previous with Seed and restores the complete
  prior document on undo.

Every successful history scenario verifies one additional entry and exact complete
workbook documents through undo and redo, strengthening the original cell-level
assertions. Setup uses public commands rather than legacy engine mutations.

The first migrated run exposed an incorrect test expectation (`rejected` instead
of `unchanged` for one-cell fill); it did not expose a product defect. The first
build required acknowledging nullable undo/redo outcomes. Both were corrected in
the migrated tests; no product algorithm changed. An attempted edit used the wrong
working directory and wrote nothing before being reapplied from the repository root.

`fill-session.ts` still participates in SpreadsheetSession and its legacy context
menu types. It cannot be removed independently yet. Retire those remaining
consumers after their own contract reviews; this increment removes the obsolete
eight-case test consumer, not the whole legacy fill implementation.

Validation passes: all 1,721 session tests / 238 files, session TypeScript build, root checks (871/871 reviewed mappings), and diff checks. Logs: `.tmp/fill663-session.log`, `.tmp/fill663-build-final.log`, `.tmp/fill663-check.log`; eight focused cases also pass in `.tmp/fill663-cases-final.log`. The latest whole-workspace result remains increment 662; no new browser or full-workspace run is claimed.

## Increment 664 — cleanup contracts and execution-time table bounds

Captured the four whitespace and six duplicate-removal declarations and hashes in
`workbook-legacy-session-cleanup-test-baseline.json`, then removed their old suites.
Eight guarded cases in `workbook-cleanup-retirement.test.ts` plus the retained
current whitespace/duplicates suites cover the ten original scenarios:

- Overlapping whitespace selections retain five unique selected cells, four changed
  strings, selection, one exact document undo/redo, and a no-op without history.
  A fresh descriptor is required after mutation; replaying an old revision rejects,
  as already tested in workbook-trim-whitespace.test.ts.
- The current context menu emits and executes the same captured trim descriptor.
  Legacy boolean callback dispatch and malformed legacy command shapes are retired.
- Editing and oversized selections disable cleanup. Current read models avoid
  computing the selection count while editing; the old editing count of one is
  not a requirement to scan disabled selections.
- Text-length validation rejects both candidate trim writes atomically, preserving
  document and history, including the original spaced strings.
- Selected duplicate comparison columns retain the original Product/Qty/Total
  fixture, compact Mint, rewrite its formula to =B4*2 (value 8), preserve E5, select
  the compacted result, and restore complete documents through undo/redo.
- Headerless cleanup compares only the selected column, preserving the first Qty.
- The retained current active-table case locks headers, uses the durable table
  command and now explicitly checks one removed row and one unique row.
- A captured table command rejects after table growth, preserving document and
  history. A directly submitted current-revision command also rejects an oversized
  table; this assertion exposed the product defect described below.
- Current-region discovery uses the bounded 100,000-cell API, while merged and
  fragmented sources are disabled. The obsolete engine-method spy is replaced by
  a spy on the current captured workbook read API.
- Oversized range selections, no comparison columns and header-only sources disable
  application and provide no command.

The first focused run had an incorrect test expectation for createTableFromReference
(`status` instead of its `{ok: true}` result); correcting it produced 16 passing
current cases. Further review showed the oversized-table execution contract was
not covered by stale-revision rejection alone. Adding a fresh-revision direct
submission failed: the table was modified despite the read model's 100,000-cell
limit. The current session now checks table area when a queued duplicate-removal
command executes, after revision validation and before runtime mutation. The read
model and executor share the limit constant. This preserves session ownership of
product command eligibility and leaves the standalone runtime API unchanged.
Evidence of the pre-fix failure is `.tmp/cleanup664-size-regression.log`.

Legacy cleanup facets remain referenced by SpreadsheetSession/context-menu
composition; their implementation removal follows the remaining consumer reviews.

Validation: all 1,719 session tests / 237 files, session TypeScript build, root checks (871/871 mappings) and diff checks pass. The final lookup guard is additionally verified by all 16 focused cleanup cases. Logs: `.tmp/cleanup664-session-final.log`, `.tmp/cleanup664-build-final.log`, `.tmp/cleanup664-check-final.log`, `.tmp/cleanup664-final-guard.log`. No fresh app/browser/full-workspace result is claimed.

## Increment 665 — retire Text to Columns implementation

Removed the 716-line text-to-columns-session.ts implementation, its ten-case test
suite, its facet construction/property wiring in SpreadsheetSession, and unused
legacy command/read-model type exports. Full path/symbol searches found no other
consumers. Shared parser functions and quote/parser types are re-exported directly
from their existing core owner, preserving the current UI's dependency. Original
source/test hashes and case declarations are in
workbook-legacy-session-text-to-columns-test-baseline.json.

The guarded current workbook-text-to-columns.test.ts suite now has eleven cases.
Original contracts map as follows:

- Quoted preview/defaults: same Tea/Rabat/Coffee fixture, exact default input,
  source/destination range and labels; availability and output values verified.
- Overwrite permission: rejection preserves document/history; approved output
  preserves bold/yellow formatting, selects A1:B1 and restores exact documents in
  one undo/redo entry. Reusing captured revision rejects.
- Cross-sheet output: same ragged numeric rows, destination values, stale trailing
  field cleared, SUM recalculated to 20, exact B3:D4 selection and 4x4 grid.
- Invalid source/delimiter/quote/destination/merge states: explicit errors for
  multiple columns, empty delimiter, delimiter matching quote, unterminated text,
  invalid destination, merged source and merged destination.
- Parse error on another sheet: exact Output!B3 single-cell destination and A1
  error-row label survive failed parsing.
- Blank Pivot output: existing current case submits generated blank writes,
  rejects, and preserves workbook identity and history.
- Blank spill-child output: disabled preview and direct session submission both
  reject; source formula, child value 15, workbook identity and history survive.
- Validation failure: current case rejects a field and rolls back all writes and
  planned grid growth, retaining workbook identity and history.
- Limits: 10,001 source rows reject in availability, preview and direct execution;
  the existing wide-output case rejects 100,010 rectangular output cells.
- No-op: current case returns unchanged without history, with additional queued
  navigation/clipboard/editor ownership checks retained.

No product behavior changed. The obsolete API's boolean dispatch and write-result
wrappers are replaced by current structured outcomes; blocked previews expose no
command, and direct invalid submissions remain guarded at execution. The refreshed
legacy import inventory no longer includes the retired module.

Validation: all 1,711 session tests / 236 files, three current Text to Columns dialog DOM tests, session build, app TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. Logs: `.tmp/columns665-session-final.log`, `.tmp/columns665-dom.log`, `.tmp/columns665-build-final.log`, `.tmp/columns665-app-types.log`, `.tmp/columns665-check-final.log`. Latest full-workspace acceptance remains increment 662.


## Increment 666 — retire legacy whitespace and duplicate-removal implementations

Removed trim-whitespace-session.ts (233 lines) and remove-duplicates-session.ts
(512 lines), their SpreadsheetSession facets/properties, old public API type
exports, and the old context-menu cleanup section and dispatch wiring. Original
implementation hashes are added to workbook-legacy-session-cleanup-test-baseline.json.
The ten original test declarations were migrated in increment 664, including the
execution-time size-limit defect found and fixed there. No additional tests or
assertions were deleted in this increment.

Full reference searches showed only legacy composition/context-menu references to
these facets after test migration. The current workbook-context-menu.ts and its
cleanup descriptors remain intact. Retained old context-menu tests for clipboard,
structural, outline and Pivot behavior continue to pass. The fill facet remains
because seeded metamorphic tests still exercise it; this cleanup does not remove
unreviewed fill consumers.

Validation passes: all 1,711 session tests / 236 files; 60 current Grid and Remove
Duplicates dialog DOM tests; session build; app TypeScript build; root checks
(871/871 reviewed mappings); diff checks. Logs: .tmp/cleanup666-session.log,
.tmp/cleanup666-dom.log, .tmp/cleanup666-build.log, .tmp/cleanup666-app-types.log,
.tmp/cleanup666-check.log. The regenerated legacy import inventory now contains
43 non-test session files referring to the old workbook package. Remaining legacy
composition/feature contracts and final acceptance remain open. Performance
optimization stays deferred.

## Increment 667 — retire delimited-text session facet

Removed delimited-text-session.ts (229 lines), its five-case legacy suite,
SpreadsheetSession wiring/properties, and obsolete import/export option/result
exports. Reference searches found no remaining consumers outside the removed
composition root. Source/test hashes and original declarations are preserved in
workbook-legacy-session-delimited-text-test-baseline.json.

The guarded current import/export suites preserve all five original contracts:

- The Sales Q1 fixture imports seven nonempty cells in a new active named sheet,
  preserves the west field and numeric input syntax, selects A1, and leaves blank
  fields unmaterialized. Its exact occupied-cell count replaces the old receipt's
  written-cell counter.
- A Sheet1 name collision creates Sheet1 2. Existing current tests additionally
  cover queued case-insensitive collisions, mutable input ownership and sanitized,
  length-limited sheet names.
- Importing the complete 3x3 fixture into a 2x2 workbook grows the default grid to
  3x3 and retains every source input. One history entry restores the exact complete
  before/after documents through undo/redo.
- The current export fixture computes 10/20 formula values and verifies CSV/TSV
  escaping, including a quoted multiline field, at an offset used range independent
  of selection. Additional checks cover locale formatting and captured snapshots.
- Empty CSV and TSV exports have the exact active sheet id/name and empty text.

No product algorithm changed. Current guarded fixtures avoid loading either the
legacy engine or SpreadsheetSession. Existing import tests also preserve navigation,
clipboard and editing ownership across queued work. The old synchronous import
receipt is replaced by the current command outcome plus authoritative snapshot
checks. The current public runtime APIs and app controls remain intact.

Validation passes: 1,708 session tests / 235 files; three current delimited-text control DOM tests; session and app TypeScript builds; root checks (871/871 mappings); diff checks. Logs: `.tmp/csv667-session.log`, `.tmp/csv667-dom.log`, `.tmp/csv667-build.log`, `.tmp/csv667-app-types.log`, `.tmp/csv667-check.log`. The regenerated inventory has 42 non-test session files referring to the old workbook package. Broader retirement and final acceptance remain open; performance optimization stays deferred.

## Increment 668 — retire legacy status-bar facet

Removed status-bar-session.ts and its SpreadsheetSession construction/property
wiring. Moved the still-used SpreadsheetStatusBarReadModel interface to the shared
status-bar-summary.ts owner and retained its public export, so the current renderer
and UI no longer refer to a legacy implementation file. Removed the seven-case
status-bar describe block from SpreadsheetSession.integration.test.ts; all other
integration sections remain. Captured full original file, extracted suite and
implementation hashes plus original declarations in
workbook-legacy-session-status-bar-test-baseline.json.

The guarded current workbook-status-bar suite now contains seven cases. Original
contracts are preserved through exact mixed numeric/text totals and edit mode;
mostly empty selected-grid totals; large sparse selections and captured snapshot
stability; a real 10,001-populated-cell rejection with no partial totals; shared
percentage formatting and mixed-format suppression; formula/error/text-only/blank
semantics; and exact overlap/disjoint deduplication. Existing current resource-limit
recovery and format undo assertions remain. Four cases were added; the large sparse
and shared-format contracts were already exercised by the current suite.

No performance tuning or timing assertions were added. The old tests whose names
mentioned dense scans asserted totals rather than instrumentation; current tests
retain those result contracts. Bounded resource behavior is explicitly verified.
No product algorithm changed; this removes legacy code while preserving its shared
semantic type in a current owner.

Validation: all 1,705 session tests / 235 files, 20 current workspace-shell DOM cases, session/app TypeScript builds, root checks (871/871 reviewed mappings), and diff checks pass. Logs: `.tmp/status668-session.log`, `.tmp/status668-dom.log`, `.tmp/status668-build.log`, `.tmp/status668-app-types.log`, `.tmp/status668-check.log`. The refreshed inventory has 41 non-test session files referring to the old workbook package. Broader retirement and final acceptance remain open; performance work remains deferred.

## Increment 669 — retire legacy format-painter facet

Removed format-painter-session.ts, its five-case suite, public legacy API types,
and SpreadsheetSession facet/state/equality wiring. Source/test hashes and original
declarations are in workbook-legacy-session-format-painter-test-baseline.json.
Current format-painter state and commands are unchanged. Legacy clipboard helpers
remain for separate consumer review.

Current coverage maps all five original cases:

- Capture/cancel: existing current tests retain independent clipboard data, source
  range labels, immutable captures after source edits, cancellation and edit-mode
  rejection. The old payload shape with empty input strings is retired; effects
  still prove destination values/formulas are never replaced.
- Tiling: the new rich fixture verifies destination input/formulas, bold/italic and
  number formats, exact border color/width, retained validation, column width 77,
  no created merges, one history entry and exact undo/redo documents.
- Clipped source: formula, cell-value operand and color-scale threshold formulas
  captured from B1 are checked at D4, including the E4 upper threshold.
- Merged destination: both D4/E4 receive formatting, the top border remains exact,
  the painter clears, and undo restores the complete document including the merge.
  The existing blank-source/merged-destination test remains.
- Persistence: the rich painted document is serialized, loaded through the current
  session loader and compared exactly, covering cells, borders, number formats and
  conditional rules. This replaces the old engine-owned persistence callback.

The first new tiling assertion expected separate per-cell conditional-format rules.
The current implementation coalesces coverage and retains formula bindings. After
verifying coverage, the test now reloads the document and changes D4 and F5
independently in both directions, asserting only the corresponding E4/G5 formatting
activates. This proves the original translated-reference behavior without requiring
an obsolete storage shape. Evidence of that test mismatch is
.tmp/painter669-focused.log; corrected three-case coverage passes in
.tmp/painter669-focused-final.log. No product algorithm changed.

Validation: all 1,703 session tests / 235 files, the focused current toolbar paint/drag/command-finder cancellation DOM case (34 unrelated cases skipped), session/app TypeScript builds, root checks (871/871 mappings), and diff checks pass. Logs: `.tmp/painter669-session.log`, `.tmp/painter669-dom.log`, `.tmp/painter669-build.log`, `.tmp/painter669-app-types.log`, `.tmp/painter669-check.log`. The refreshed inventory has 40 non-test session files referring to the legacy workbook package. Remaining feature/composition cleanup and final acceptance stay open; performance optimization stays deferred.


## Increment 670 — remove orphaned format-painter clipboard helpers

Source searches found captureSelectionFormatting and paintClipboardFormats only at
their declarations after the increment-669 facet removal. Removed both from
clipboard-actions.ts. The painter was also the only caller supplying false for
private applyClipboardPaste's updateClipboardState option, so removed that argument
from its overloads/implementation and simplified its now-always-true condition.
Remaining copy/paste/paste-special paths retain their existing state-update logic.
Shared cell-format cloning and clipboard cloning remain used and are preserved.
The source fingerprint and retired symbol names are saved in
workbook-legacy-painter-helper-retirement.json; 58 lines are removed. No test was
removed or weakened, and no new mirrored implementation test was added.

Validation: all 1,703 session tests / 235 files, all 35 current workspace clipboard
DOM cases, session TypeScript build, root checks (871/871 mappings), and diff checks
pass. Logs: .tmp/clipboard670-session.log, .tmp/clipboard670-dom.log,
.tmp/clipboard670-build.log and .tmp/clipboard670-check.log. No fresh app type build
or full-workspace/browser result is claimed. The remaining legacy import count is
unchanged; clipboard-actions.ts still serves other legacy consumers. Remaining
feature/composition cleanup and final acceptance stay open. Performance work stays
deferred.


## Increment 671 — migrate three Go To Special predicate contracts

Moved the original blank-cell, distant single-cell formula search, and text/error
subtype fixtures from SpreadsheetSession.integration.test.ts into the current
workbook-special-selection.test.ts. Exact selected coordinates are preserved;
replacement tests additionally check workbook/history identity and unchanged
recent targets. Both legacy entry points are guarded against import. Retired
source bodies and fingerprints are recorded in
workbook-legacy-session-special-selection-baseline.json. The new command returns
an outcome rather than the old target display-label payload, so assertions use
the authoritative selection snapshot.

The legacy Go To facet remains: hyperlink navigation and named-range setup still
consume it. Its remaining region, visibility, validation, dialog, and name-box
contracts require review before retirement. No production behavior changed.

Validation: all 1,703 session tests / 235 files, session TypeScript build, root
checks (871/871 mappings), and diff checks pass. Logs:
.tmp/go-to671-session.log, .tmp/go-to671-build.log, .tmp/go-to671-check.log.
No fresh app/browser or full-workspace validation is claimed. Product completion,
remaining legacy retirement, and final acceptance remain open. Performance tuning
stays deferred as reaffirmed by the user; priority is recorded in
workbook-deferred-performance.md.


## Increment 672 — finish migrating Go To Special integration fixtures

Moved the six remaining special-selection cases from the legacy integration suite
to workbook-go-to-special-retirement.test.ts. They cover current region and the
last cell, empty-region fallback and absent last cell, combined hidden/filter
visibility, coalesced validation-only ranges, missing validation coverage, and
numeric cells with no errors. Tests invoke the current Go To command dispatcher,
guard against loading either legacy implementation, and check exact selections,
canonical recent targets and workbook/history identity or complete failed-command
snapshot identity. The original source bodies and fingerprints are retained in
workbook-legacy-session-go-to-special-baseline.json.

The filtered-row fixture now creates a real range filter excluding the original
End value and checks the resulting filteredRows map before selecting visible
cells. This preserves the original geometry without adding a private state setter.
Validation-only coverage works on the current runtime without a product fix.
The legacy result's display label is replaced by authoritative selection/recents;
its labels are not a current navigation result contract.

Legacy Go To implementation remains for name-box, hyperlink and navigation
consumers. The main legacy session unit suite also retains its dispatch test.
No production behavior changed, and no performance experiment was run.

Validation: all 1,703 session tests / 236 files, session TypeScript build, root
checks (871/871 mappings), and diff checks pass. Logs:
.tmp/go-to672-session.log, .tmp/go-to672-build.log, .tmp/go-to672-check.log.
No new app/browser or full-workspace result is claimed. Remaining legacy
composition cleanup and final product acceptance remain open.


## Increment 673 — restore Go To and name-box clipboard outline dismissal

Reviewing the remaining legacy dispatch fixtures exposed a current-path product
regression: successful Go To dialog navigation and name-box creation/navigation
left the copied-range outline visible. Added regressions reproduce both failures
in .tmp/go-to673-regression.log. Clipboard data itself must remain available.

Added the session-owned dismissClipboardOverlay operation and call it after a
successful Go To descriptor. Direct goTo navigation retains its existing behavior.
Name-box navigation dismisses after success; queued name creation captures its
clipboard epoch and dismisses in the commit publication only if that epoch is
still current. No-op and rejected submissions preserve state. A newer copy while
creation is queued remains visible and retains its data.

A synchronous navigation subscriber can also create a newer copy. The initial fix
failed that regression (.tmp/go-to673-reentrant-regression.log); Go To dispatch now
checks captured clipboard identity, and name-box navigation checks its captured
epoch before dismissal. Both subscriber paths are exercised. Existing current
workspace navigation and named-range DOM tests now assert outline dismissal and
clipboard preservation through the actual UI.

No legacy dispatch fixture is removed yet: its malformed-command contract still
requires review before removing that API. This increment prioritizes the discovered
correctness gap; no performance optimization was attempted.

Validation: all 1,706 session tests / 236 files, 16 current navigation/named-range
DOM cases, session and app TypeScript builds, root checks (871/871 mappings), and
diff checks pass. Final logs: .tmp/go-to673-session-final.log,
.tmp/go-to673-dom-final.log, .tmp/go-to673-build-final.log,
.tmp/go-to673-app-types-final.log, and .tmp/go-to673-check-final.log.
Remaining legacy retirement and final acceptance remain open; no full-workspace
or compiled-browser verification is claimed for this increment.


## Increment 674 — retire legacy Go To dispatch and special-selection implementation

The current command dispatcher now captures plain input and validates its kind,
reference string, supported special kind and optional value subtype list before
navigation. Invalid inputs return invalidReference without changing the session;
accessor-backed input is rejected without invoking the getter. The new regression
previously threw on null (.tmp/go-to674-regression.log). Name-box submission already
rejected non-string input; its migrated fixture now checks the exact error and
unchanged state, exact Budget range, no-op behavior and clipboard preservation.

Migrated the original dialog fixture (Revenue/Budget sorting, C5 navigation and
last-cell canonical recents) and retired the two legacy dispatch test blocks.
Removed legacy Go To special selection, dispatch/execute, name-box dispatch and
submission, dialog model, unused callable factory, command validation helpers and
their obsolete public types. The old facet shrinks from 527 to 165 lines; direct
reference navigation, recent targets and named-range definition remain for their
existing legacy consumers. The implementation and test fingerprints, original
test bodies and replacement paths are saved in
workbook-legacy-session-go-to-dispatch-baseline.json. Special-selection fixtures
were migrated in increments 671–672; outline dismissal was restored in 673.

Current dispatch/name-box suites explicitly reject imports of the legacy engine
and session. The remaining direct-navigation facet is not claimed retired.
Performance work remains deferred.

Validation: all 1,706 session tests / 236 files, 53 current navigation/name-manager/
formula-editing DOM cases, session and app TypeScript builds, root checks (871/871
mappings), and diff checks pass. Logs: .tmp/go-to674-session.log,
.tmp/go-to674-dom.log, .tmp/go-to674-build.log, .tmp/go-to674-app-types.log,
.tmp/go-to674-check.log. Legacy import inventory refreshed; direct navigation
still imports workbook types. Remaining legacy composition and final acceptance
remain open. No full-workspace or compiled-browser run is claimed here.


## Increment 675 — remove legacy hyperlink types from the current dialog

The current hyperlink dialog had one caller, WorkbookHyperlinkDialog, but accepted
a union of current/legacy commands and built its model from an Omit of the legacy
read model. Removed that compatibility signature: it now accepts the actual
WorkbookHyperlinkReadModel and WorkbookHyperlinkCommand without a generic wrapper.
The app type bridge imports these contracts from the current runtime entry.

Moved the shared hyperlink target kind, draft and error types into the neutral
hyperlink-types.ts module. Both implementations use that module; workbook-hyperlink
no longer imports the legacy facet, even for types. Runtime exports the shared
types and its inferred read model. Legacy type aliases remain on the legacy entry
for its existing consumers. No runtime logic, product behavior, or tests changed.
The source fingerprint and scope are recorded in workbook-hyperlink-type-retirement.json.

The dependency trace also confirms that legacy hyperlink activation still calls
the remaining Go To facet, and the legacy context menu still calls the hyperlink
facet. Those implementations and their seven-case suite require migration before
removal. This increment removes the app compatibility dependency first.

Validation: all 1,706 session tests / 236 files, all 11 current workspace file/link
DOM cases (the hyperlink filter matched the suite title), session and app
TypeScript builds, root checks (871/871 mappings), and diff checks pass. Logs:
.tmp/hyperlink675-session.log, .tmp/hyperlink675-dom.log,
.tmp/hyperlink675-build.log, .tmp/hyperlink675-app-types.log,
.tmp/hyperlink675-check.log. Remaining legacy retirement and final product
acceptance are open; performance work stays deferred.


## Increment 676 — retire the legacy hyperlink facet

Migrated all seven original hyperlink fixtures into the guarded current
workbook-hyperlink-retirement.test.ts: foreign worksheet name availability,
explicit workbook scope over a same-name local range, bare-port URL normalization
and rejection, separate labels/targets and exact history, sheet/range/name targets,
external fragments/unsafe protocols, and ordinary/special/cut clipboard semantics.
History assertions now compare whole documents; removal preserves display text,
and cut undo restores the complete pre-move document.

Added current interaction coverage that actually activates cross-sheet single and
rectangular links, a foreign worksheet-scoped name, and an explicit workbook name
shadowed locally. Selection and workbook/history identity are checked. Current
session destination results are semantic data; interaction owns internal navigation
and the app handles external effects. The retired queued host-event ID/consumption
mechanism is not restored. Existing interaction external/unsafe routing and current
workspace link activation tests cover that ownership split.

Removed hyperlink-session.ts (569 lines), its seven-case suite, legacy
SpreadsheetSession composition/property/export wiring, and the old context-menu
hyperlink section/commands. Current workbook-context-menu is unchanged and retains
its hyperlink coverage. Root URL-safety export now points directly to the shared
hyperlink-url module. Shared current types established in 675 remain. Baseline
fingerprints, case titles and coverage mapping are recorded in
workbook-legacy-session-hyperlink-test-baseline.json; pre-removal local backups are
.tmp/hyperlink676-old-source.ts and .tmp/hyperlink676-old-test.ts.

No product behavior needed changing. The remaining Go To facet no longer has a
hyperlink caller; its direct navigation/name-definition tests remain for the next
retirement review. Performance tuning remains deferred.

Validation: all 1,706 session tests / 236 files, 91 interaction tests / 13 files,
69 current grid and workspace file/link DOM cases, session/interaction/app
TypeScript builds, root checks (871/871 mappings), and diff checks pass. Logs:
.tmp/hyperlink676-session.log, .tmp/hyperlink676-interaction.log,
.tmp/hyperlink676-dom.log, .tmp/hyperlink676-build.log,
.tmp/hyperlink676-interaction-build.log, .tmp/hyperlink676-app-types.log,
.tmp/hyperlink676-check.log. Import inventory refreshed. Remaining legacy cleanup
and final acceptance stay open; no fresh full-workspace or compiled-browser
verification is claimed.


## Increment 677 — retire the remaining legacy Go To facet

Moved three direct-navigation fixtures into the guarded current workbook-go-to
suite: define/select the original B2:C3 named rectangle, quoted Sales Q1 navigation
followed by case-insensitive Block navigation with exact canonical recents, and
out-of-bounds rejection preserving the selected rectangle and empty recents.
Existing current tests retain hidden-sheet rejection, editing/merge behavior,
scoped names, and original/reloaded document navigation.

Two legacy editor/label fixtures now define their named-range setup directly
through the engine; their editor and label assertions remain unchanged. The legacy
Pivot fixture retains its chart assertions and is renamed accordingly. Its removed
name-binding assertions are covered by the current name-box test, which selects an
exact Pivot result, creates a bound name and verifies that it follows report
movement. Find/replace assertions about Go To recents move to the current suites:
find and replace already preserve recents; the Find All command test now explicitly
checks recents identity after selecting a result. The old hidden-sheet Go To
assertion is covered by the existing current hidden-sheet rejection test.

Removed go-to-session.ts (165 remaining lines), its composition/property/export,
and legacy recentGoToTargets state/default/equality fields. No callers remain.
Detailed retired bodies, fingerprints and assertion mappings are retained in
workbook-legacy-session-go-to-retirement.json. The Pivot result-reference helper
remains because the legacy chart facet still uses it. No product behavior changed
in this increment; performance work remains deferred.

Validation: all 1,706 session tests / 236 files, 16 current navigation/name-manager
DOM cases, session and app TypeScript builds, root checks (871/871 mappings), and
diff checks pass. Logs: .tmp/go-to677-session.log, .tmp/go-to677-dom.log,
.tmp/go-to677-build.log, .tmp/go-to677-app-types.log, .tmp/go-to677-check.log.
Import inventory refreshed. Remaining legacy feature/composition cleanup and final
product acceptance remain open. No fresh full-workspace/compiled-browser run is
claimed for this increment.


## Increment 678 — broad verification and next contract gap

A fresh full-workspace validation follows increments 663–677. No product sources
are being changed during this checkpoint. The direct import inventory now lists
38 non-test session files referring to the legacy workbook package; eight contain
value bindings. Those counts describe direct syntax, not bundled reachability.
Legacy SpreadsheetSession and the session package's production dependency remain.

The next contract review found a confirmed Find-dialog clipboard outline gap.
The legacy dispatch fixture expects successful Find Next to hide the outline while
preserving clipboard data, and Find All to keep it visible. Current
executeWorkbookFindCommand does not dismiss it. A standalone reproduction against
the current runtime (`.tmp/find-overlay-678.ts`, output `.tmp/find-overlay-678.log`)
finds A2 successfully with outlineVisible true and clipboardRetained true.
The current WorkbookFindDialog directly uses this dispatcher. Fix this with
current-session/UI coverage after the stable broad checkpoint; a passing broad
suite alone does not cover or close this known gap.

Validation completed successfully: full npm test passed all workspace builds and
root checks, then 11,517 tests / 1,578 files / 37 workspaces. This includes all
965 app tests, 1,706 session tests, 91 interaction tests and 396 renderer tests.
Evidence: .tmp/full-workspace-678.log. No timing benchmark was run. The reproduced
Find outline regression remains open and is explicitly called out in the refreshed
requirements checkpoint. This broad pass does not claim completion of the remaining
legacy cleanup or final compiled-product/schema/adapter acceptance.


## Increment 679 — fix Find/Replace outline dismissal and retire its legacy dispatcher

The new guarded workbook-find-clipboard suite reproduced all five missing outline
dismissals: Find Next, selecting a Find All result, Replace Next, Replace Match and
Replace All (.tmp/find679-regression.log). Current dispatch now dismisses the
submitted clipboard outline after success, retains clipboard contents, and checks
captured clipboard identity to preserve a newer copy. Find All and rejected
commands preserve the outline/state. Tests cover a queued replacement, a copy from
a navigation subscriber, exact replacement contents and one-entry undo.

The decision to dismiss is captured before awaiting replacement. A caller-mutated
queued descriptor initially suppressed dismissal; its regression failed in
.tmp/find679-descriptor-regression.log and is now covered. The original standalone
reproduction reports outlineVisible false and clipboardRetained true in
.tmp/find679-repro-fixed.log. Current navigation DOM coverage checks successful
Find Next, unchanged outline during Find All, and dismissal when choosing a result.

Retired the old Find dialog fixture and its execute/dispatch methods, command types
and root exports (94 implementation lines). Original source/test fingerprints and
the retired body are recorded in workbook-legacy-find-dispatch-retirement.json.
Direct legacy find/replace methods remain pending their integration-fixture review.
No performance work was performed. The first type build caught a test-fixture union
that mixed Find options with replacement options; the fixture now narrows Find Next
explicitly. This was a test typing correction, not a product behavior change.

Final validation: all 1,714 session tests / 237 files, six current navigation DOM
cases, session/app TypeScript builds, root checks (871/871 mappings), and diff
checks pass. Logs: .tmp/find679-session-final.log, .tmp/find679-dom-final.log,
.tmp/find679-build-final.log, .tmp/find679-app-types-final.log,
.tmp/find679-check-final.log. The broad 678 checkpoint predates this fix; no fresh
full-workspace/compiled-browser claim is made. Remaining retirement and final
acceptance stay open.


## Increment 680 — retire the remaining legacy Find/Replace facet

Reviewed the twelve remaining legacy integration fixtures and the validation suite's
replacement rejection. Nine guarded current tests preserve formula-reference
replacement/recalculation, replacement of a selected result, occurrence counts,
whitespace/exact-empty semantics, workbook-wide replacement, case/whole-cell
options, wildcard counting, displayed-value versus formula lookup/replacement, and
validation rejection. Changed documents receive exactly one history entry, with
whole-document undo/redo checks. Validation failures preserve document/history and
identify the exact rejecting cell through the current validationFeedback read model
instead of the retired nested error payload.

Three navigation/list fixtures are covered by existing current find/find-command
coverage and the original/reloaded find-order fixture. The latter now asserts full
snapshot identity when a workbook-wide search fails after cross-sheet navigation.
The old validation suite retains its unrelated clipboard and toolbar assertions.

Removed find-session.ts (333 remaining lines), session composition/property and
obsolete type exports, and twelve migrated integration test bodies. The fingerprints,
case list, removed validation assertion and coverage mappings are recorded in
workbook-legacy-session-find-retirement.json. Original local backups use the
.tmp/find680-old-* prefix. No product behavior changed in this increment.
The direct legacy import inventory now has 37 non-test session files, seven with
value bindings. Remaining legacy APIs and final acceptance still require work;
performance optimization remains deferred.


Final validation: 1,711 session tests / 238 files, session and app TypeScript
builds, root boundary/parity checks (871/871 mappings), and diff checks pass.
Six navigation DOM tests passed in the focused run. Evidence is retained in
.tmp/find680-session-final.log, .tmp/find680-build-final.log,
.tmp/find680-app-types-final.log, .tmp/find680-check-final.log and
.tmp/find680-dom.log. The reviewed Find-order evidence fingerprints were refreshed
after adding the failed-search snapshot assertion. Validation caught an accidental
removal of the adjacent table-facet initialization; it was restored before this
passing run. Remaining retirement and broader acceptance are still open.


## Increment 681 — renewed compiled acceptance

The app build passes after the Find retirement. The first browser invocation could
not bind its ephemeral local server within the sandbox; the permitted rerun reached
the product workflows. It exposed an outdated split-pane pointer fixture: omitted
isPrimary defaults to false in real PointerEvent objects, so the current grid
correctly ignores those pointerdowns. The fixture now sends primary mouse events
with accurate button state for down/move/up. All original assertions remain;
the focused split test passes 11 assertions without changing production code.
Initial evidence: .tmp/release681.log, .tmp/release681-browser.log,
.tmp/split681-focused.log and .tmp/split681-fixed.log. The next run passed all eleven
prefix groups (111 cases), then 79/82 cases in the last group. Its three failures
had the same omitted primary-pointer fields in older command-finder, zoom and
split-control fixtures. Those six event constructors now also identify primary
mouse input and accurate button state. Assertions and production pointer guards
are unchanged. Evidence: .tmp/release681-final.log. This partial result is not a
passing full acceptance claim; a fresh build/rerun follows increment 682.


## Increment 682 — Name Manager navigation clipboard correctness

A standalone reproduction (.tmp/named-range-outline681.ts and its original log)
confirmed that successful Name Manager navigation retained the copy outline. The
current command path now captures the clipboard epoch and dismisses the outline
only after successful navigation with the same epoch. This covers both defined
names and table entries, retaining paste data, document and history. A newer copy
created by a synchronous navigation subscriber remains visible; failed navigation
preserves the exact snapshot.

Four guarded tests cover these contracts; the original name-navigation test failed
before the fix (.tmp/named-range682-regression.log). The existing Name Manager DOM
workflow now checks copy identity and outline dismissal on navigation. All 1,715
session tests / 239 files, ten Name Manager DOM cases, session/app TypeScript builds,
root checks (871/871 mappings) and diff checks pass. Logs use the
.tmp/named-range682- prefix. The compiled 681 run uses the build before this fix;
it cannot validate the new production change. No performance work was added.


### Verification checkpoint 682 — correctness and retirement

Removed the remaining legacy Find/Replace facet after migrating its contracts
(increment 680). Fixed Name Manager navigation's clipboard outline while preserving
paste data, history and newer subscriber-created copies (682). All 1,715 session
tests / 239 files, ten Name Manager DOM cases, session/app builds and root checks
(871/871 mappings) pass. A fresh app build and complete sequential compiled browser
run pass 193 tests / 12 groups / 3,005 assertions. Older synthetic pointer fixtures
were corrected to send primary mouse input; assertions were retained. Evidence:
.tmp/named-range682-*.log, .tmp/release682-build.log and .tmp/release682-final.log.
The last full 37-workspace npm test checkpoint remains 678. Legacy session retirement
and final architectural review remain open. Performance optimization and timing
gates remain deferred; gaps stay in workbook-deferred-performance.md.


## Increment 683 — retire legacy Name Manager

Migrated all six original Name Manager integration fixtures into guarded current
session tests. Coverage preserves workbook/local name shadowing and formula rename,
cross-sheet navigation, immutable scope, deleted-reference repair, reserved names,
case-insensitive collisions, formula/relative values and comments, table rename,
atomic multi-name deletion, and explicit full-grid rectangles. Mutations check
whole-document undo/redo; rejected commands check snapshot identity.

The migrated whole-axis contract failed: A:A was silently converted to the current
finite worksheet height. Name Manager now rejects top-level whole-row/column
shorthand (including qualified absolute forms) for both creation and updates.
Explicit rectangles remain accepted. The check is local to name authoring; ordinary
Go To and reference picking retain their supported whole-axis navigation.
Initial failing evidence: .tmp/named-range683-focused.log. The six migrated cases
pass after the fix, including update rejection (.tmp/named-range683-session.log).

Removed named-range-session.ts (the original source fingerprint/line count and
six retired titles are in workbook-legacy-session-named-range-retirement.json),
its composition/property, obsolete root API/result/manager exports and migrated
legacy tests. Neutral NamedRangeCommand, NamedRangeErrorCode and
NamedRangeItemReadModel now live in named-range-types.ts and are exported through
the current runtime entry. The app and current semantic read model no longer
import types from a legacy facet. The current item model explicitly requires
valueUnavailable. Local source/test backups use .tmp/named-range683-old-*.

Validation: 1,715 session tests / 240 files, ten Name Manager DOM tests, session/app
TypeScript builds, root checks (871/871 mappings), and diff checks pass. Logs use
.tmp/named-range683-*.log. Direct legacy imports remain 37 session files / seven
value-binding files because the removed facet depended on SessionKernel rather
than importing the old workbook directly. This is source retirement, not a claim
that the old session dependency is gone. The full compiled checkpoint remains 682;
no fresh browser or full-workspace run is claimed for 683. Performance work remains
deferred, and remaining legacy/API/architectural acceptance stays open.


## Increment 684 — retire the legacy print facet

Migrated the thirteen original print-session fixtures into two guarded current
suites: workbook-print-controls-retirement.test.ts and
workbook-print-content-retirement.test.ts. Coverage retains scope/selection/page
layout, hyperlink display without activation metadata, durable settings, print
areas, manual page breaks, repeat rows/columns, header/footer fields, hidden rows,
merge geometry and borders, conditional formats including data bars/color scales,
table bounds, automatically inserted Pivot styles, and chart anchors/samples.
Every print-control mutation checks one history entry and full-document undo/redo;
invalid page breaks preserve snapshot identity. Content reads preserve the session
snapshot. Pivot creation uses the current automatic insertion path, preserving the
original lightGreen style assertion. Current chart samples also retain source-cell
metadata, so assertions compare the original ordered semantic fields while allowing
that metadata.

The broad validation found one additional print fixture in outline-grouping.test.ts;
it now runs through the current session too, preserving all three collapsed rows
and visible-summary/hidden-detail assertions. The legacy hidden-sheet fixture's
print-only assertion is covered by the existing current print-scope test; its
unrelated sheet and Pivot assertions remain.

Removed print-session.ts (871 lines), its legacy session property/composition,
printScope state/default/equality branch, obsolete API export, and the migrated
legacy print suite. Source hashes, test titles and the additional outline/hidden
sheet mappings are recorded in workbook-legacy-session-print-retirement.json.
Backups use .tmp/print684-old-*. Current print APIs/read-model contracts remain in
their existing modules. The direct import inventory now has 36 non-test session
files referring to the old workbook, seven with value bindings. Remaining facets
and final architectural acceptance are still open; performance remains deferred.


Final validation: 1,715 session tests / 241 files, 22 print DOM tests / three files,
session and app TypeScript builds, root checks (871/871 mappings), and diff checks
pass. Evidence: .tmp/print684-session-final.log, .tmp/print684-build-final.log,
.tmp/print684-app-types.log, .tmp/print684-dom.log and .tmp/print684-check.log.
The initial run's only failure was the remaining legacy outline-print test, now
migrated and included in the passing run. No production behavior was changed in
this increment; the full compiled checkpoint remains 682 and the full workspace
checkpoint remains 678.


## Increment 685 — retire legacy formula suggestions

Migrated all six original formula-suggestion scenarios to the current API with
legacy-import guards: numeric-run boundaries, longest-run/column-tie selection,
all five empty-argument suggestions, French display with canonical committed
input, transient preview followed by one history entry and exact undo/redo/reload,
and canceled preview preserving selection/document/history. Current document JSON
reload replaces the old persisted-state envelope. The obsolete command-descriptor
shape is retired with its dispatcher; the current API accepts a function identifier.

Added a reentrant ownership regression: a subscriber cancels the newly opened
preview and successfully copies the selection. The old startFormulaSuggestion
unconditionally cleared that newer clipboard after beginEdit returned. Capturing
the clipboard epoch and clearing only the submitted generation preserves the new
copy. Normal suggestion startup still clears its original clipboard as the current
API requires. The decisive failing run is .tmp/suggestion685-regression.log (six
migrated scenarios pass, one new-copy regression fails). Earlier draft tests were
corrected to unwrap loadWorkbookSession's result and to cancel editing before
requesting grid copy; they are not treated as product-failure evidence.

Removed formula-suggestion-session.ts (244 lines), its session property/composition,
legacy inference/descriptor/API exports and the six migrated tests. Fingerprints
and mappings are in workbook-legacy-session-formula-suggestion-retirement.json;
original local backups use .tmp/suggestion685-old-*. No performance changes were
made. Remaining legacy facets and final architectural acceptance stay open.


Final validation: 1,716 session tests / 241 files, 30 command/toolbar DOM tests /
two files, session/app TypeScript builds, root checks (871/871 mappings) and diff
checks pass. The session build's test-variable initialization error was corrected;
the final seven focused tests and session build pass in
.tmp/suggestion685-focused-verified.log and .tmp/suggestion685-build-verified.log.
The other passing logs use .tmp/suggestion685-*-final.log. Direct old-workbook
imports remain in 35 non-test session files, seven with value bindings. No new
compiled-browser/full-workspace claim is made; those checkpoints remain 682/678.


## Increment 686 — remove the chart panel's legacy reference fallback

Reference-highlight review found a remaining app-side fallback in
ChartEditorPanelView: when referenceCommands was absent, React parsed source edits,
validated range dimensions, assembled source/category/series highlights and chose
their colors. The production WorkbookChartEditorPanel always supplies the current
session's semantic referenceCommands, so that branch was obsolete compatibility
code used only by isolated UI fixtures.

referenceCommands.submit/highlight are now required. The panel sends draft text,
chart identity and target to the session for source changes and highlights.
Removed the fallback switch, range/color helpers, highlight callback properties,
the current editor's no-op setSourceHighlight wrapper, and unused app bridge types.
The main panel is 230 lines shorter. Ordinary command wrappers and transient DOM
range-picking/focus mechanics retain their existing responsibilities.

Updated isolated tests to use the same semantic submission path as production.
All eight deferred-command outcomes remain: success, rejection, false result,
changed draft, changed command owner, changed reference owner, cancellation and
unmount. Submission now also asserts the complete captured draft. The integration
fixture still checks multi-area source values, rejected source preservation,
highlight requests and unmount cleanup. Fingerprints and scope are recorded in
workbook-chart-reference-fallback-retirement.json; original backups are
.tmp/chart686-old-0.txt through -4.txt.

Validation so far: all 1,716 session tests / 241 files, 37 chart DOM tests / four
files, session build, full app build and root checks (871/871 mappings) pass.
Evidence: .tmp/chart686-*-final.log. Focused compiled chart/Pivot integration passes
all 10 tests / two groups / 333 assertions (.tmp/chart686-browser.log), against the
new app build. Diff checks pass. The legacy reference-highlight facet itself is not retired: it remains
connected to the legacy grid and conditional-format fixtures. Remaining session
retirement and architectural acceptance are still open. Performance stays deferred.


## Increment 687 — retire the legacy reference-highlight facet

Deleted the 247-line reference-highlight facet, its legacy session composition,
grid getter and public command/source exports. The current conditional-format
editor now accepts a typed reference draft or null directly, retaining the owning
worksheet and selection. React forwards the draft without constructing legacy
command descriptors. Disposed editor callbacks are ignored. The remaining legacy
chart helper owns its small range-input interface locally.

Three old assertion blocks are mapped in
workbook-legacy-reference-highlight-retirement.json to current apply-range, named
formula, chart-source and draft highlight contracts. Two guarded current-session
tests verify captured input, retained snapshots, unchanged workbook/history,
invalid-input rejection, clearing and disposed-callback isolation. Current formula
precedence and chart styling suites remain intact. Compact corner coordinates
represent the same rectangles formerly expanded into individual cells.

Validation: 1,718 session tests / 242 files, 65 conditional-format app tests / four
files, session build, full app build, root checks (871/871 reviewed mappings) and
diff checks pass. Evidence: .tmp/reference687-{session,dom,build,app-build,check}.log.
The refreshed import inventory still lists 35 non-test session files importing the
old workbook, seven with value bindings. Full workspace/browser checkpoints remain
678/682; broader retirement and final architectural acceptance are still open.
Performance optimization remains deferred; the existing large-chunk build warning
is covered by the deferred bundle review.


## Increment 688 — separate conditional-format presentation contracts

The current editor and app still imported conditional-format commands and panel
data from the legacy facet. Extracted the five semantic contracts into
conditional-format-types.ts, exposed them through the current runtime entry, and
updated current consumers. The legacy facet consumes those same declarations; it
is still retained for unmigrated fixtures. No behavior tests were deleted.

Panel settings now derive from the current workbook snapshot rather than the old
SpreadsheetSettings type. The panel contract is named ConditionalFormatPanelReadModel
and the app binding is readModel. The current editor explicitly checks its returned
panel against this contract. Type checking exposed a mutable custom-color array
declaration; the read model and its presentation consumers now accept readonly
colors, matching current snapshot ownership. Commands and rendered behavior are
unchanged. Source fingerprint and affected contracts are recorded in
workbook-conditional-format-contract-retirement.json.

Validation: all 1,718 session tests / 242 files and 65 conditional-format app tests /
four files pass. Session build and root checks (871/871 mappings) pass. The final app
type build passes (.tmp/conditional688-app-build-verified.log), as do five color
control DOM tests / two files (.tmp/conditional688-colors.log). Other logs use
.tmp/conditional688-*.log. No new browser or full-workspace claim is made. Remaining
legacy retirement and final architectural acceptance remain open; performance
optimization remains deferred.


## Increment 689 — guard color-picker completion after unmount

Review of shared color presentation confirmed that a false edit result intentionally
means no change in existing callers; that behavior remains. A separate lifecycle
regression was reproduced: resolving an edit after menu unmount still remembered
the custom color, and resolving a palette save after unmount still called onClose.
Both new tests fail against the original implementation in
.tmp/color689-regression.log (two failing, two passing).

The picker now captures its effect lifetime and checks it after each asynchronous
step, before remembering the color, closing, or setting error/pending state. This
does not cancel an already submitted edit or palette mutation. It suppresses later
work owned by the removed menu. Existing rejection/retry and unchanged-color
behavior are retained.

All ten tests across picker, workbook font-color and conditional-format editor
DOM suites pass (.tmp/color689-dom.log). App type-build evidence is
.tmp/color689-build.log. No session/runtime behavior changed and no performance
work was undertaken. Remaining legacy retirement and broader acceptance remain open.


## Increment 690 — retire legacy conditional-format input helpers

Moved the two legacy formula/range-helper and panel/selection fixtures to guarded
current-editor tests. They preserve French formula canonicalization/localization,
range separators and bounds, named-reference labels/highlights, reference-picking
replacement, custom colors, settings and selection-dependent clear availability.
Current highlights use compact rectangle corners rather than expanded cell lists.
The standalone fixture explicitly installs the aggregate formula pack; the first
focused attempt omitted it, so that failure was fixture setup rather than a product
localization defect. Both migrated cases pass with the required pack.

Removed fourteen legacy helper methods, their interface members and the old
selection view-model declaration/export (169 lines net). Kept panel/Pivot methods
and mutation methods required by remaining legacy fixtures. The source fingerprint,
removed test bodies and replacement mapping are in
workbook-conditional-format-helper-retirement.json.

The first full check caught an over-removed shared range-intersection import still
needed by legacy clear operations; it was restored before final validation. Final
1,718 session tests / 243 files, session build and app type build pass; logs use
.tmp/conditional690-*-final.log;
root checks pass (871/871 mappings). Remaining legacy retirement and architectural
acceptance are open. Performance remains deferred.


## Increment 691 — retire legacy conditional-format panel and Pivot readers

Migrated the Pivot-values conditional-format fixture to the current session and
automatic Pivot insertion flow, guarded against loading the old workbook/session.
The fixture uses Region/Units/Sales data, selects the Sales measure, verifies its
caption/report/scope, authors the greater-than-25 rule, checks its materialized
ranges and scope lookup, and verifies effective formatting plus exact document
undo/redo. Current generated measure IDs replace the old engine's ID scheme.

Removed the legacy panel reader, Pivot scope reader, active-rule reader and private
active-cell scope helper, plus unused format-settings/separator context callbacks.
The facet is 62 lines shorter and retains only rule mutations. Reference-edit type
exports now come directly from the neutral formula helper module rather than the
legacy facet. Source fingerprint, removed fixture and replacement mapping are in
workbook-conditional-format-pivot-retirement.json.

The focused migration test passes (.tmp/pivot691-focused.log). All 1,718 session
tests / 244 files, session build and app type build pass. Full validation logs are .tmp/pivot691-{session,build,app-build,check}.log. Root checks pass with 871/871
reviewed mappings. No new compiled-browser or full-workspace claim is made. Legacy
mutation retirement and final architectural acceptance remain open. Performance
optimization remains deferred.


## Increment 692 — migrate rule dispatch and restore copy-outline dismissal

Migrated two legacy dispatch/history fixtures to the current conditional-format
editor. The copied-range outline assertion failed against the current editor on
the first add command (.tmp/conditional692-focused.log); rule history already
passed. Committed conditional-format operations now dismiss the outline only when
the captured clipboard identity is still current and the editor remains live.
Paste data is retained. Remembering a custom color does not dismiss the outline.

Four focused cases now pass: add/update/duplicate/move/clear outline behavior,
exact document undo/redo through add/update/duplicate/delete, a new copy made by a
commit subscriber, and missing/unchanged commands preserving the old outline.
The source remains first after duplication; the dispatcher test moves that source
down. Increment 693 explicitly verifies placement and corrects the earlier note
that incorrectly claimed the clone could precede its source.

Removed the 80-line legacy execute/dispatch implementation, interface entries and
unused clipboard callback from facet composition. Direct legacy mutations remain
for unmigrated integration fixtures. Removed fixture bodies and source fingerprint
are recorded in workbook-conditional-format-command-retirement.json.

All 1,720 session tests / 245 files pass; session build and root checks (871/871
mappings) pass. The app type build and all 65 conditional-format app tests / four
files pass (.tmp/conditional692-{app-build,dom}.log);
other evidence uses .tmp/conditional692-*.log. Full workspace and compiled-browser
checkpoints remain historical; final retirement and architectural acceptance are
not complete. Performance optimization remains deferred.


## Increment 693 — retire legacy duplicate/delete/reorder/clear mutations

Migrated six integration fixtures to guarded current-session editor tests. They
retain effective-format precedence through updates/reorder/delete and history,
source-following duplicate placement and matching fields, full selected clearing,
four-region trimming around an interior cell, overlapping-only multi-area clearing,
and active-sheet clear-all with history. Several history checks now compare exact
documents in addition to rule counts and rendered formats.

The source confirms duplicates are inserted immediately below their owner; the new
fixture proves it at the session level. Corrected the inaccurate increment 692 note
and made its dispatch fixture explicitly assert and move the source rule. No
production duplication behavior changed.

Removed five legacy mutation methods and interface entries, plus their unused
range-intersection import: 101 lines net. Only legacy rule creation/update remains
in this facet. Fingerprints, removed test bodies and replacements are recorded in
workbook-conditional-format-mutations-retirement.json.

All six focused cases pass (.tmp/conditional693-focused.log). The full session
suite, session build and app type build pass. Full validation logs use .tmp/conditional693-{session,build,app-build,check}.log. Root checks pass with
871/871 reviewed mappings. The remaining evaluation/structural/persistence fixtures
need migration before the facet can be removed entirely. Performance stays deferred.


## Increment 694 — retire legacy updates and preserve omitted rule fields

Migrated four legacy contracts: explicit apply-range creation/update, stop-if-true
priority behavior, empty regular-format rejection and out-of-grid range rejection.
A fifth regression, derived from the legacy update implementation, exposed that
the current editor replaced omitted ranges with the live selection and dropped an
existing stop-if-true flag. Four cases passed and that case failed against the
original editor (.tmp/conditional694-regression.log).

The current editor now defaults omitted update ranges and stop-if-true to the
existing rule. Explicit ranges and false remain effective. All five focused cases
pass after the fix; rejected creation also verifies unchanged workbook, history
and clipboard identities/outline. Removed the three legacy update methods and
interface entries (111 lines), leaving only add-rule APIs in the old facet. Source
fingerprint, removed fixtures and replacement mapping are in
workbook-conditional-format-update-retirement.json.

All 1,721 session tests / 247 files pass, along with the session build and root
checks (871/871 reviewed mappings). The app type build and all 65 conditional-format
app tests / four files pass (.tmp/conditional694-{app-build,dom}.log). Other evidence is in
.tmp/conditional694-*.log. Legacy creation/evaluation/structural/persistence
fixtures and broader architectural acceptance remain open. Performance stays
deferred.


## Increment 695 — migrate conditional-format structural and reload fixtures

Moved five legacy fixtures to guarded current-session tests: custom formula row
insertion, cell-value formula operand row insertion, color-scale/data-bar/icon-set
formula column insertion, cross-sheet deletion to #REF!, and durable-document
serialization/reload. The original projected range/formula and effective-format
assertions remain. Reload also compares the full current document. The new tests
use current commands directly, without recreating a legacy engine facade.

The initial cross-sheet fixture omitted the required sheet name and therefore
never created its second owner. Corrected it to create Sheet2 and assert successful
creation; all five focused cases pass. This was a fixture error, not evidence of
a product regression. Removed legacy persistence types from the old integration
file. Removed test bodies and source fingerprint are recorded in
workbook-conditional-format-structure-retirement.json.

Reload coverage now targets the current durable document rather than legacy
autosave data, whose compatibility is outside the requested scope. This migration
does not claim new browser-persistence or native-byte-adapter verification.
The full session suite, session build and root checks (871/871 mappings) pass.
Validation logs use .tmp/conditional695-{session,build,check}.log; focused evidence
is .tmp/conditional695-focused-fixed.log. Remaining legacy evaluation and other
integration fixtures still keep the creation facet alive. Performance stays deferred.


## Increment 696 — migrate the conditional-format evaluation matrix

Moved 33 evaluation fixtures to current commands and snapshot formatting, guarded
against loading the legacy workbook/session. They retain original comparison
cases, relative formula operands, error/non-match behavior, text/blank/duplicate
matching, two/three-color scales with explicit/formula/percentile stops, data-bar
ratios and axes, ranking/ties, averages, custom formulas and explicit dates.
Expected numeric ratios, colors, authored fields and effective-format assertions
are unchanged. The full formula preset is explicit in the new fixture.

The first run passed 32/33; the remaining failure was a missed helper rename, then
all 33 passed (.tmp/conditional696-focused-fixed.log). No production behavior was
changed. Removed the corresponding old fixtures and unused imports; the old
integration file shrank from 1,367 to 245 lines. Six cases remain for cell identity,
read-model/base-format separation, named/cross-sheet operands and relative-date
clock/locale behavior. Other clipboard/table fixtures still use legacy creation.

Source fingerprint, all removed test bodies and the replacement mapping are in
workbook-conditional-format-evaluation-retirement.json. The full session suite,
session build and root checks (871/871 mappings) pass. Full validation logs use
.tmp/conditional696-{session,build,check}.log. Legacy creation retirement and final
architectural acceptance remain open. Performance optimization remains deferred.


## Increment 697 — remove the final legacy conditional-format integration file

Migrated the five remaining session contracts for authored/display format
separation, effective cell read models, named/absolute cross-sheet operands, all
ten relative-date operators and the French week boundary. Tests freeze only Date
and exercise the current captured evaluation clock, restoring it after each case.
All five focused tests pass (.tmp/conditional697-focused.log).

The sixth fixture tested the pure formatting library's cell/format identity
guarantee. Its owning package already tested identity without rules; added the
non-matching-rule identity assertions there, preserving the rest of the old
contract without keeping a legacy workbook/session fixture. Removed the remaining
245-line conditional-formatting.integration.test.ts. Its full source, fingerprint
and replacement mappings are recorded in workbook-conditional-format-read-retirement.json.

All 59 conditional-formatting package tests / four files and the full session
suite pass, as do both package builds. Full validation
logs use .tmp/conditional697-{session,domain,build,domain-build,check}.log. Root
checks pass with 871/871 mappings. The creation facet remains because other legacy
clipboard/table integration fixtures still use it. Final architecture/acceptance
work remains open, and performance optimization stays deferred.


## Increment 698 — retire the final legacy conditional-format facet

The ten remaining creation calls only prepared rules for retained legacy clipboard
and clearing fixtures. Replaced them with direct calls to the fixture's existing
workbook engine, like neighboring validation setup; all downstream clipboard,
clear, formatting and history assertions remain. Creation/evaluation contracts
were migrated to current APIs in the preceding increments. No replacement session
compatibility wrapper was introduced.

Deleted the 130-line conditional-format facet, its public property/interface,
composition and root export. The separate 209-line legacy validation module became
unreachable except for one formula-operand predicate used by legacy clipboard
code. Moved that predicate unchanged beside its sole caller and deleted the unused
validation module. Both source fingerprints and exact fixture substitutions are
recorded in workbook-legacy-conditional-format-retirement.json.

The full session suite passes 1,720 tests / 249 files after facet removal. After
the predicate move, all 188 affected legacy clipboard/integration tests / two files
pass. Session build and root checks (871/871 mappings) pass; final app type-build
evidence is .tmp/conditional698-app-build-final.log. Other logs use
.tmp/conditional698-*.log. Refreshed inventory shows 34 non-test session files
importing the old workbook, seven with value bindings. Other facets, the legacy
workbook and final architectural/acceptance review remain open. Performance stays
deferred.


## Increment 699 — renew full workspace and compiled acceptance

After the conditional-format retirement and correctness fixes, ran the complete
root npm test command with Node 24.13.1. All builds, root boundary/parity checks and
11,533 tests / 1,591 files / 37 workspaces pass. This includes 967 app tests / 145
files, the current native/XLSX adapters and the full session/runtime suites.
Evidence: .tmp/full-workspace-699.log.

Against the app build produced by that command, ran all twelve compiled
runtime-release groups sequentially with Bun.WebView: 193 tests / 3,005 assertions,
zero failures. File/save/reload, charts, grid/commands/navigation, Pivot behavior,
printing and shell cases all pass in one run. Evidence: .tmp/release699-browser.log.
No implementation or fixture repair was required during this acceptance pass.
Counts and scope are captured in workbook-acceptance-699.json. Diff checks pass.

These results renew the broad checkpoints from increments 678/682. They do not
prove completion of remaining legacy retirement, schema/adapter reconciliation or
final architectural acceptance. Performance benchmarks and optimization remain
deferred under the user's priority.


## Increment 700 — remove orphaned conditional-format formula helpers

Removed 134 lines of unreachable labeling, highlight extraction and formula
normalization helpers from conditional-format-formulas.ts. Repository import
inspection confirms the remaining reference-edit helper is consumed by both
current conditional-format and data-validation editors; its behavior and exported
input/output aliases remain unchanged. The app has separate live normalization
helpers, which were not removed. Original source and fingerprint are recorded in
workbook-conditional-format-orphan-retirement.json.

All 1,720 session tests / 249 files pass. Session and app builds, root boundary
checks and 871/871 parity mappings pass. Evidence: .tmp/conditional700-*.log.
No new behavior or timing claim is introduced. The broad acceptance checkpoint
remains increment 699; remaining legacy facets and final architectural review
are still open. Performance optimization remains deferred, with the user's
2026-09-26 priority reaffirmed in workbook-deferred-performance.md.


## Increment 701 — separate current validation contracts from the legacy facet

Extracted the validation command and selection read-model definitions into
data-validation-types.ts, with neutral DataValidationCommand and
DataValidationSelectionReadModel names. Current draft preparation and dialog
editor no longer import the legacy data-validation-session implementation even
for types. Both current and legacy implementations consume the shared semantic
contracts through explicit imports; root and runtime public exports expose them.

The current editor now declares WorkbookDataValidationEditorResult for its actual
committed/unchanged, invalid-rule and write-failed outcomes. The app consumes that
result through the runtime API instead of importing a legacy result contract
that carries old engine error types. No runtime branch or behavior changed; the
legacy result remains for its still-live legacy consumers. Extraction provenance
is recorded in workbook-data-validation-contract-retirement.json.

All 1,720 session tests / 249 files and four validation-dialog DOM tests / two
files pass, as do session/app builds and root checks with 871/871 mappings.
Evidence: .tmp/validation701-*.log. Legacy validation behavior still needs migration
and the facet remains live; this removes its current-editor contract dependency
rather than claiming that retirement is complete. Performance work stays deferred.


## Increment 702 — migrate validation locale and formula-copy contracts

Replaced four legacy validation-session fixtures with current-runtime tests that
throw if either the old workbook or SpreadsheetSession is imported. Preserved
Arabic decimal separator/ASCII digit checks, Arabic date serial round trips,
French formula canonicalization/localization, and numeric/custom formula reference
relocation through validation-only clipboard paste. Added exact document undo/redo
checks for both date applications and formula copies. Explicit aggregate/logical
formula packs make registry dependencies visible. Removed fixture bodies and
provenance are recorded in workbook-data-validation-locale-retirement.json.

The initial new fixture used an incorrect document accessor, then assumed that
reapplying a rule was a no-op. Corrected the fixture to the public snapshot document
API and verified both application history entries: applying validation creates a
replacement rule. No production behavior changed. All four replacement cases pass,
as do the full 1,720 session tests / 250 files, session build and root boundary/parity
checks (871/871). Evidence: .tmp/validation702-focused-final.log,
.tmp/validation702-session.log, .tmp/validation702-build.log and
.tmp/validation702-check.log. Remaining legacy validation editor, dropdown,
checkbox and write-enforcement cases are still retained for migration.


## Increment 703 — migrate validation write enforcement and list choices

Replaced five legacy session fixtures with current editor/session tests guarded
against legacy workbook and SpreadsheetSession imports. The cases retain rejected
list drafts and custom error messages, allow warning edits and clear feedback on
a valid dropdown choice, enforce checkbox rules across editor/paste/clear, and
propagate values-only paste rejection/warnings through both direct session methods
and semantic command dispatch. Rejections assert unchanged workbook identity and
history. The list creation/dropdown case checks range coverage, labels, input
message, target cell ownership, choice dispatch and exact document undo/redo.

Legacy toolbar result shapes and localized message codes are mapped to current
session outcomes and typed validation issues rather than copied as compatibility
APIs. Original fixture bodies and mapping notes are recorded in
workbook-data-validation-enforcement-retirement.json. All five replacement cases
passed on the existing implementation; no runtime changes were needed.

Full session verification passes 1,720 tests / 251 files. Session build, root
boundary checks and 871/871 parity mappings pass. Evidence:
.tmp/validation703-focused-final.log, .tmp/validation703-session.log,
.tmp/validation703-build.log and .tmp/validation703-check.log. Seven legacy
validation fixtures remain, including checkbox read/toggle, rejected double-click,
live sources and numeric/temporal/custom-formula enforcement. Their retention
continues to block deletion of the legacy facet; performance remains deferred.


## Increment 704 — migrate numeric enforcement and retire legacy selection reader

Migrated four legacy fixtures to guarded current-session tests: French decimal
operands and formula-valued edits, text-length validation and validation-only
clipboard copying, date/time operand display and enforcement, and custom-formula
editor/paste/clear rejection. Original accepted/rejected inputs and undo sequences
remain, with typed current feedback replacing legacy localized message codes.
Text-length paste rejection additionally preserves exact workbook identity and
history. Initial fixture translation used the wrong selectCell signature; changed
it to the public semantic selection API before final verification. No production
validation behavior needed repair.

These migrations removed the final consumers of the legacy validation selection
reader. Deleted getSelectionViewModel, formatRanges and their numeric/temporal
formatting helper and imports: 116 implementation lines. Shared current selection
contracts remain in data-validation-types.ts. Original tests and implementation
are captured in workbook-data-validation-numeric-retirement.json. Three fixtures
remain in the legacy test file: checkbox values, rejected double-click editing,
and live range/named-range sources.

The four replacement tests and full 1,720 session tests / 252 files pass, as do
root checks with 871/871 mappings. Session build passed; final app build evidence
is .tmp/validation704-app-build.log. Other evidence is
.tmp/validation704-focused-final.log, .tmp/validation704-session.log,
.tmp/validation704-build.log and .tmp/validation704-check.log.


## Increment 705 — retire the legacy data-validation facet

Migrated the last checkbox and live-source fixtures to guarded current session
APIs. They cover blank/checked/unchecked transitions and exact history, invalid
and formula-cell toggle rejection, range parsing, range/named-range dropdown
values, source updates and previous-read-model stability. Migrated rejected
double-click editing into the real WorkbookGrid DOM test: two pointer down/up
pairs followed by double-click preserve the rejected draft, selected cell, editor
focus, workbook and history, while exposing the custom validation error. A bare
synthetic double-click does not model the preceding pointer commit; the complete
event sequence passes without a product change.

Removed the legacy data-validation test file, facet implementation, API/property,
composition and unused command-result export. The still-live legacy grid checkbox
helper and renderer/feedback types are isolated in the 82-line
legacy-data-validation-read-models.ts; no replacement facet was added. Four
retained insert-copy-cells assertions in session/native/XLSX suites read their
existing SessionState feedback directly rather than through the removed accessor.
Original sources and substitutions are captured in
workbook-data-validation-facet-retirement.json.

Verification passes 1,719 session tests / 252 files, 59 grid DOM tests, 91 native
format tests / 25 files and 127 workbook-XLSX tests / 19 files. Root boundary/parity
checks pass 871/871 mappings. Evidence uses .tmp/validation705-*.log. Session,
renderer and app builds also pass, with logs retained separately. Remaining legacy grid helpers
and other session facets still require retirement; performance stays deferred.


## Increment 706 — retire obsolete validation overlay implementations

Repository-wide consumer inspection found no product callers for the old
validation-dropdown overlay or checkbox-overlay builder. The checkbox builder
retained one legacy primitive test. Ported that case to the current renderer with
the identical scroll/layout geometry and exact button rectangle (241,66,18,18),
then exercised its session toggle command and captured-snapshot stability. The
current test rejects loading the legacy workbook. Existing current dropdown tests
cover range/named sources, merged/frozen placement and scrollbar-aware clipping.

Deleted both obsolete overlay modules and their renderer/app reexports, the old
checkbox fixture, and the now-unused legacy dropdown/option session types. The
remaining legacy checkbox read helper is still consumed by grid-read-session and
the shared canvas contracts; it is not claimed retired. Source fingerprints,
removed bodies and mapping notes are in workbook-validation-overlay-retirement.json.

The replacement test and full renderer suite pass: 396 tests / 88 files. Root
boundary/parity checks pass 871/871 mappings. Evidence is .tmp/validation706-*.log,
including passing session, renderer and app build logs. Performance work remains
deferred, and broader legacy retirement/final acceptance remain open.


## Increment 707 — retire legacy grid display and object-reuse helpers

Migrated four grid-read fixtures to guarded current-session tests: captured locale
settings, active sheet dimensions, cell display/alignment/color, and captured
cell/merge stability across later document changes. Removed 124 implementation
lines from the legacy grid facet: display-setting/formatting helpers, previous-cell
and previous-merge reuse methods, their equality helper and unused public aliases.
Grid sizing stays until its remaining integration consumers are migrated.

The old object-reuse assertions are allocation contracts. Inspection confirms the
current single-cell reader returns freshly owned immutable models; batch reads use
a separate bounded cache. Correctness now asserts frozen captured contents and
changed/new cell and merge values. The allocation difference is explicitly logged
in workbook-deferred-performance.md for later review rather than adding cache
optimization. The initial new fixture incorrectly expected current single-cell
object identity; the settings fixture also needed a literal function-language type.
No production behavior was changed to satisfy either fixture assumption.

All four replacement cases and 1,719 session tests / 253 files pass. Root checks
pass 871/871 mappings. Session, renderer and app builds pass. Evidence: .tmp/grid707-focused-final.log,
.tmp/grid707-session.log and .tmp/grid707-check.log. Build evidence is recorded in
.tmp/grid707-build-final.log, .tmp/grid707-renderer-build.log and
.tmp/grid707-app-build.log. Original fixture/implementation bodies are preserved
in workbook-grid-read-helper-retirement.json. Remaining grid/Pivot readers and
other legacy facets still block completion.


## Increment 708 — remove orphaned cell-data wrappers

After increment 707, cell-data.ts had no product callers or public exports. Deleted
its cloneCellData/areCellDataEqual/getStableCellData wrappers and their three private
wrapper tests. The clone/equality wrappers delegated to retained workbook cell
transfer primitives; the previous-object reuse wrapper existed for the retired
grid helper. No replacement compatibility layer was added. Source bodies and
fingerprints are preserved in workbook-cell-data-wrapper-retirement.json.

Verified retained primitive and current snapshot ownership coverage: 11 tests /
two files pass, including deep clone/equality across CellData fields and immutable
captured snapshot reads. Full session verification passes 1,716 tests / 252 files,
and root boundary/parity checks pass 871/871 mappings. Evidence:
.tmp/celldata708-primitives.log, .tmp/celldata708-session.log,
.tmp/celldata708-check.log and .tmp/celldata708-build.log. Performance reuse
differences remain documented in increment 707; remaining legacy grid/facet
retirement and final acceptance are still open.


## Increment 709 — migrate grid expansion and selection-sensitive batches

Replaced two legacy integration fixtures with guarded current-session tests. Paste
from B2 expands the owner from 2x2 to 3x4 without resizing its sibling, selects the
pasted extent, records one history entry, and restores exact document contents and
per-sheet dimensions through undo/redo. Active-sheet dimension reads come directly
from its captured worksheet metadata. Batch reads retain the original six-cell
coverage and update selection flags and changed content while preserving captured
values and frozen arrays.

Removed the unused legacy getGridSize method and its API declaration. Legacy
engine-call-count assertions and private lazy paste-history representation are
recorded in workbook-deferred-performance.md for later comparison; current
correctness uses visible results, ownership and exact history outcomes. No cache
or timing optimization was attempted. Original fixtures and method source are in
workbook-grid-batch-retirement.json.

Both replacement tests and all 1,716 session tests / 253 files pass. Root checks
pass 871/871 mappings. Session, renderer and app builds pass. Evidence uses
.tmp/grid709-*.log. Remaining legacy grid callers are confined to two PivotTable
fixtures, while renderer type dependencies also remain. Broader retirement and
final acceptance are still open.


## Increment 710 — retire the legacy grid-read facet

Added guarded current-session coverage for generated PivotTable cells, complete
eight-cell output batches and header/body style metadata. Migrated covered-merge
reads, anchor resolution, 2x2 extents and single-anchor batch behavior. Removed
only the corresponding grid assertions from retained Pivot structural/style and
merge-selection fixtures; their mutation, history and toolbar assertions remain.
The full suite found one additional grid consumer through a local alias, which was
migrated before final verification.

Deleted the 427-line grid-read facet, its composition/property and public API/types.
Renderer cell/table/worksheet primitive contracts now reference format-neutral core
types directly. The app cell view uses the current session read model; an initial
direct core import was rejected by the boundary checker and corrected. Canvas
checkbox data now uses the current WorkbookCheckboxReadModel, allowing deletion
of the legacy checkbox read helper and type. Its paint fixture uses the current
command descriptor with rule identity. Only the legacy validation feedback type
remains in legacy-data-validation-read-models.ts for other retained facets.

Final verification passes 1,718 session tests / 254 files, 396 renderer tests /
88 files, session/renderer/app builds and root checks with 871/871 mappings.
Evidence: .tmp/grid710-session-final.log, .tmp/grid710-renderer.log,
.tmp/grid710-build-final.log, .tmp/grid710-renderer-build.log,
.tmp/grid710-app-build.log and .tmp/grid710-check-final.log. Removed sources and
mappings are in workbook-grid-facet-retirement.json. Other legacy facets, workbook
retirement and final architectural/acceptance review remain open; performance
optimization remains deferred.


## Increment 711 — separate Pivot cell style contracts from the legacy grid

Removed the orphaned createPivotTableCellStyleReadModel helper after the legacy
grid facet retirement. Its style interface remains necessary for current canvas
and print consumers, so moved the unchanged fields to the neutral semantic
pivot-table-style-read-model.ts module as PivotTableCellStyleReadModel. Updated
renderer, print and public root/runtime type exports. No current value-producing
path or style derivation changed. Provenance is recorded in
workbook-pivot-style-contract-retirement.json.

Full session and renderer suites pass: 1,718 tests / 254 files and 396 tests /
88 files. Root boundary/parity checks pass 871/871 mappings. Evidence uses
.tmp/pivotstyle711-*.log, including separate package/app build logs. This removes
a current-consumer type dependency on a legacy implementation; remaining Pivot
and context-menu behavior is still live and awaits retirement. Performance
optimization remains deferred.

The fresh app build also caught an overbroad legacy CellData parameter on the
alignment helper: current multi-area hyperlink shapes are valid cell metadata but
do not fit that legacy full-cell contract. Narrowed getCellDisplayTextAlign to its
input/value/format projection, preserving its implementation. All 22 focused
display/current-cell tests pass; corrected build logs are
.tmp/pivotstyle711-build-final.log and .tmp/pivotstyle711-app-build-final.log;
both corrected builds pass. The renderer build also passes.


## Increment 712 — current outline context-menu coverage

Replaced six legacy outline-grouping fixtures with six guarded current-runtime
fixtures covering row/column menu grouping and ungrouping, command availability,
whole-band collapse reconciliation, visible directional navigation, manual Show
hidden behavior, nested depth changes and exact document/selection history. The
old fixture file is removed; provenance and explicit semantic mappings are in
workbook-outline-menu-retirement.json. No production behavior changed.

Current menus keep unavailable Show commands disabled instead of omitting them.
Current history restores the pre-command selection. Direct address selection can
include hidden cells, so navigation coverage uses directional commands that skip
hidden axes rather than importing the old setActiveCell coercion. The first
focused run exposed this API distinction; the final six current tests pass.

Remaining legacy context-menu/structural facets are still live. This increment
retires only the migrated fixtures. Performance optimization remains deferred.

Validation passes: all 1,718 session tests / 254 files, session TypeScript build,
and root boundary/parity checks (871/871 reviewed mappings). Evidence:
.tmp/outline712-focused.log, .tmp/outline712-session.log,
.tmp/outline712-build.log and .tmp/outline712-check.log. git diff --check passes.

## Increment 713 — current context-menu coverage and rejected Clear behavior

Migrated three legacy integration cases into four guarded current-runtime cases:
row/column structural and clipboard menu availability, copy/paste plus clear/hide
routing, and validation-rejected Clear. Removed the old cases while keeping the
remaining context-menu facet and its unmigrated provenance/Pivot/guard tests.
Source and mappings are in workbook-context-menu-retirement.json.

The migration exposed premature clipboard-outline dismissal in clearSelection:
it ran at submission even when validation later rejected the mutation. Dismissal
now waits for a non-rejected outcome and checks disposal and the captured clipboard
epoch, preserving newer copies. Regression coverage verifies rejected clear keeps
workbook, history, selection and clipboard outline intact; successful clear hides
the outline. Existing completion-listener coverage verifies a newer copy survives.

Current copy-paste intentionally retains its capture and outline for repeated
paste, unlike the old facade. Clipboard menu entries route host clipboard effects;
spreadsheet work uses current session methods. No performance optimization was
introduced. Broader legacy retirement and final acceptance remain open.

Validation passes: 1,719 session tests / 255 files; 22 app workspace-command DOM
tests; session TypeScript build; root boundary/parity checks (871/871 reviewed).
Evidence: .tmp/menu713-focused.log, .tmp/menu713-session.log,
.tmp/menu713-app.log, .tmp/menu713-build.log and .tmp/menu713-check.log.
git diff --check passes.

## Increment 714 — clipboard insertion ownership and provenance

Replaced the legacy private-payload provenance fixture with five guarded current
session tests. Captured cut menu commands reject after source edits or deletion;
fresh menus disable both shifts and rejections preserve workbook/history/selection
and clipboard. Copy insertion remains available after source edits/deletion and
uses the original captured data with exact document undo/redo. Foreign exported
cut data pastes without acquiring cut authority or changing its source session.

The current session owns its clipboard privately, so forged legacy payloads are
not an app input. The cross-session fixture exercises the actual document-import
boundary instead. Its initial assertion expected invalidInsertCut; current import
correctly leaves no local cut clipboard and reports clipboardEmpty. The final
fixture verifies that outcome explicitly. Removed the obsolete integration fixture
and made its helper module-private; the remaining legacy facet still uses it.
Provenance and mappings: workbook-insert-provenance-retirement.json. No production
behavior or performance optimization changed. Full legacy retirement remains open.

Validation passes: all 1,723 session tests / 256 files (including the corrected
five new cases), session TypeScript build, root boundary/parity checks (871/871
reviewed mappings), and git diff --check. Final evidence:
.tmp/provenance714-session.log, .tmp/provenance714-build.log,
.tmp/provenance714-check.log. The focused log records the initial diagnostic run.

## Increment 715 — Pivot context-menu migration

Added two guarded current-runtime fixtures for Pivot menu region selection and
manual grouping/ungrouping. They verify menu descriptors, semantic selection
ranges, unchanged workbook/history for navigation, stale command rejection,
restored labels and exact document undo/redo. Both focused cases pass.

Removed the legacy menu-specific blocks from Pivot fixtures. Their broader Pivot
assertions remain and now dispatch directly through the legacy Pivot facet, which
is still awaiting retirement; asynchronous grouping results are awaited explicitly.
Source blocks and mappings are recorded in workbook-pivot-menu-retirement.json.
The deletion-guard tests still consume the old context-menu facet, so the facet
cannot yet be removed. No product behavior or performance optimization changed.

Validation passes: 1,725 session tests / 257 files, session TypeScript build,
root boundary/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/pivotmenu715-focused.log, .tmp/pivotmenu715-session.log,
.tmp/pivotmenu715-build.log and .tmp/pivotmenu715-check.log.

## Increment 716 — remove the legacy context-menu facet and model

Migrated all 14 deletion-guard menu cases to guarded current-session coverage:
row/column deletion through partial merges, tables, filters, spills, Pivot sources,
Pivot output and protected sheets. The current tests exercise actual prepared menu
availability and command rejection, preserving workbook identity, history, selection,
clipboard and outline visibility. Session pending-state publications are allowed;
none may publish a changed workbook on rejection. Constant-array spills avoid a
function-pack dependency; current Pivot sources are created via a live report.

Removed grid-context-menu-session.ts (323 lines), grid-context-menu-model.ts
(886 lines), their facade wiring/public exports and the migrated legacy guard file.
The preceding increments migrated the other consumers. Source search finds no
remaining old menu imports or gridContextMenu property usages in packages/apps.
The renderer's generic placement API is separate and remains live. Provenance and
semantic mappings: workbook-context-menu-facet-retirement.json. Performance
optimization remains deferred; other legacy facets and final acceptance are open.

Validation passes: 1,725 session tests / 257 files; session, renderer and app
production builds; root boundary/parity checks (871/871 reviewed); and
git diff --check. Evidence: .tmp/menu716-focused.log, .tmp/menu716-session.log,
.tmp/menu716-build.log, .tmp/menu716-renderer.log, .tmp/menu716-app.log,
.tmp/menu716-check.log. App large-chunk warnings remain a documented deferred
performance concern, not a failed correctness gate.

## Increment 717 — remove orphaned legacy fill APIs

After context-menu retirement, the old fill facet has only seven copy-fill calls
in legacy metamorphic and adapter round-trip tests. Removed unused series-command
creation/dispatch, toolbar and dialog read models, series execution branch,
associated private helpers and public types. The facet shrinks from 264 to 90
lines; its remaining copy-fill/history/validation behavior is unchanged.

Current fill-selection, toolbar-fill and guarded fill-retirement tests already
exercise the replacement commands, direction availability, series defaults,
controlled series, validation and exact history. Source and coverage mappings are
recorded in workbook-fill-orphan-retirement.json. No tests were removed in this
increment; remaining copy-fill users still prevent full facet retirement.
Performance optimization stays deferred.

Validation passes: 1,725 session tests / 257 files; 91 native-format tests /
25 files; 127 workbook-XLSX tests / 19 files; session TypeScript build; root
boundary/parity checks (871/871 reviewed); and git diff --check. Evidence:
.tmp/fill717-session.log, .tmp/fill717-native.log, .tmp/fill717-xlsx.log,
.tmp/fill717-build.log and .tmp/fill717-check.log. Removed public type names have
no remaining packages/apps references.

## Increment 718 — current fill round trips at native and XLSX boundaries

Replaced the legacy fill fixture in each adapter range-mutation suite with a
standalone guarded current-session test. Both author formula and checkbox sources,
copy-fill them through current session commands, verify exact undo/redo and one
history entry, export bytes, import and load a fresh current runtime. Reloaded
formulas, numeric/boolean values, background/bold formatting, top borders and
boolean checkbox validation are checked at every filled row.

Native v2 requires exact document equality and zero diagnostics. XLSX requires
only the explicit checkbox-to-TRUE/FALSE-control warning, zero import diagnostics,
and preserved boolean validation/presentation on reload. Source/mapping evidence
is in workbook-fill-adapter-retirement.json. Four legacy fill calls are removed;
three calls remain in the old seeded mutation suite. No performance work was added.

Validation passes: 91 native tests / 26 files, 127 XLSX adapter tests / 20 files,
both package TypeScript builds, root boundary/parity checks (871/871 reviewed),
and git diff --check. Evidence: .tmp/fill718-focused.log,
.tmp/fill718-native.log, .tmp/fill718-xlsx.log, .tmp/fill718-native-build.log,
.tmp/fill718-xlsx-build.log and .tmp/fill718-check.log.

## Increment 719 — retire the remaining legacy fill facet

Migrated the four seeded rich-metadata fill cases and two merge/Pivot rejection
assertions to six guarded current-runtime cases. They preserve the same seeds and
multiplier generation, translated formulas/values, hyperlink/note/comment content,
validation, formatting, borders, manual/filter-hidden rows and exact history.
A real current filter command replaces direct legacy filteredRows injection.
Rejected fills preserve workbook/history/selection/clipboard and outline visibility.

The first focused run exposed the expected comment-identity difference: current
copy-fill generates fresh comment/mention IDs and rebases reply references. The
final tests verify copied-thread semantic content and fresh canonical IDs with
correct parent/mention relationships rather than requiring duplicate legacy IDs.
All six focused tests pass. Other operations in the legacy metamorphic suite stay.

Removed fill-session.ts, facade construction/property wiring and public exports;
no old fill facet callers or imports remain in packages/apps. Provenance and
mappings are in workbook-fill-facet-retirement.json. This finishes legacy fill
facet removal, not the entire legacy session or workbook retirement. Performance
optimization remains deferred.

Validation passes: 1,727 session tests / 258 files, session TypeScript and app
production builds, root boundary/parity checks (871/871 reviewed) and
git diff --check. Evidence: .tmp/fill719-focused.log, .tmp/fill719-session.log,
.tmp/fill719-build.log, .tmp/fill719-app.log and .tmp/fill719-check.log.
The app build additionally reports an unsupported includeDependenciesRecursively
configuration key; inspect that stale configuration separately from deferred
bundle-size optimization. It does not fail this build.

## Increment 720 — remove ignored bundler configuration

Inspected the installed Rolldown validation schema after the increment 719 build
warning. includeDependenciesRecursively is accepted only on the global
codeSplitting object, not on an individual group. Removed the unsupported setting
from the grid-renderer group. Moving it globally would change chunking behavior,
so this cleanup only removes the ignored option. No dependency upgrade or bundle
optimization is part of this change. Captured pre-build JavaScript/CSS hashes for
comparison and recorded the rationale in workbook-build-config-cleanup.json.

Validation: app production build and root boundary/parity checks pass (871/871).
All 17 emitted JavaScript/CSS asset paths and SHA-256 hashes exactly match the
pre-cleanup build. The invalid-option warning is absent. Remaining large-chunk
and JSZip browser-externalization notices are unchanged. Evidence:
.tmp/build720-app.log, .tmp/build720-check.log, .tmp/build720-before.json and
workbook-build-config-cleanup.json. git diff --check passes.

## Increment 721 — broader verification exposed chart draft reset

Started full npm test plus compiled-browser acceptance. All builds/root checks
passed, and the workspace run reached interaction after passing the preceding
suites. It stopped on an outdated assertion that a validation-rejected Delete
must hide the clipboard outline. Updated only that assertion to the preserved
pre-command outline required by increment 713; all 91 interaction tests pass.
This interrupted run is not a new complete-workspace checkpoint.

The first compiled-browser group found a real chart issue: after renaming to
Sales Mix, later interactions saved Chart 1 again. Added a deterministic DOM
regression showing any new equal-title read-model object reset a typed draft.
ChartEditorPanelView now synchronizes titleDraft only when the selected chart ID
or saved title changes, while still updating its retained read model normally.
The regression verifies unrelated publications preserve the draft, Enter followed
by saved-title acknowledgement/blur does not submit an old title, and external
renames still synchronize. All 16 focused chart DOM tests pass. The initial build
caught the new Proxy mock's type assertion; corrected its explicit test-only cast.

The source audit finds 31 session implementation files importing old workbook
and ten remaining legacy session facets. The old context-menu and fill facets are
gone. Final architecture and retirement remain incomplete; performance work stays
deferred. Original failure evidence: .tmp/full-workspace-721.log,
.tmp/release721-browser.log and .tmp/chart721-regression-before.log.

Final repair verification passes: all 969 app tests / 145 files, 91 interaction
tests / 13 files, 16 focused chart DOM tests, corrected app production build,
root checks (871/871 reviewed), and all four compiled chart browser cases /
161 assertions, including the original failing scenario. Evidence:
.tmp/check721-app.log, .tmp/check721-interaction.log,
.tmp/chart721-regression-after.log, .tmp/chart721-build-final.log,
.tmp/check721-root.log, .tmp/chart721-browser-final.log. Summary and current
retirement inventory: workbook-acceptance-721.json. A fresh complete workspace
and all-group browser checkpoint is still required after these repairs.


## Increment 722 — clean broad verification after repairs

Full npm test exits successfully: all package/app builds, root boundary/parity
checks (871/871 reviewed), and 11,542 tests / 1,603 files across
37 workspaces. This includes all 969 app tests and the corrected interaction
expectation. All 193 compiled Bun.WebView cases / 12 groups / 3,005 assertions
pass in one sequential browser run. No product source changed during verification.

Evidence: .tmp/full-workspace-722.log, .tmp/release722-browser.log and
workbook-acceptance-722.json. git diff --check passes. This supersedes 699 as
the current broad correctness checkpoint, while preserving 721's discovered
failures and repair evidence. Ten old session facets and the legacy workbook
dependency remain; complete retirement and final gate review are still required.
Performance optimization remains deferred.

## Increment 723 — separate shared sheet read-model contracts

Current sheet reads already share sheet-read-models.ts with the legacy facade,
but exported types still carried legacy Spreadsheet prefixes and called semantic
tab data a ViewModel. Renamed the seven shared types to neutral read-model names
and exported them directly from their owning module through both public root and
runtime entry points. Removed the facade's type re-export. The legacy facet now
consumes these shared contracts without owning their public path.

No fields, derivation functions, mutation behavior or stored documents changed.
This is a contract cleanup before further sheet-facet migration, not removal of
the still-used sheet commands/tests. Mappings and source hashes are recorded in
workbook-sheet-contract-retirement.json. Performance optimization remains deferred.

Validation passes: all 241 focused session tests / four files, session and app
production builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. The first focused invocation ran from repo root without the
session package's setup-formula-preset.ts and produced missing-function failures
in legacy fixtures. Rerunning from packages/session with its configured setup
passes all cases; no product fix was needed. Final evidence:
.tmp/sheets723-tests-final.log, .tmp/sheets723-build.log,
.tmp/sheets723-app.log and .tmp/sheets723-check.log.

## Increment 724 — current sheet visibility and move coverage

Replaced two legacy fixtures with guarded current-session tests for hide/unhide
recovery, visible tabs and hidden inventory, cross-sheet formulas, visible-only
Pivot insertion destinations, last-visible hide/delete rejection, repeated-unhide
no-op history, hidden-owner ordering and identity-based move commands. Exact
undo/redo document and selection checks accompany the state-changing operations.

Removed the unused legacy getVisibilityModel wrapper and its facet type/import;
the shared visibility derivation remains live in the current read-model module.
Current hidden activation throws instead of returning false and is verified not
to mutate state. Current move destinations use beforeSheetId identities and omit
hidden sheets; legacy visible-index conversion is not a current API. Provenance:
workbook-sheet-visibility-retirement.json. Other sheet facet APIs still remain.
Performance optimization is deferred.

Validation passes: all 1,727 session tests / 259 files, the session build,
root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/sheets724-session.log, .tmp/sheets724-build.log and
.tmp/sheets724-check.log. The latest full workspace and browser checkpoint
remains increment 722; complete legacy retirement and final gate review remain
open.

## Increment 725 — current sheet mutation and copy history

Migrated two legacy history/copy fixtures plus the single-sheet move/copy read
assertion to guarded current-session coverage. Each create, move, rename, delete
and copy is checked for exactly one history step and exact document, active-sheet
and selection restoration in both directions. Copied values, generated unique
names, destination order and unchanged-move atomicity remain covered. Current
copy redo restores the copied sheet as part of exact session history, rather than
retaining the legacy facade's original active sheet.

Removed the now-unused legacy getMoveCopyModel API, wrapper and imports. Shared
move/copy derivation remains live through the current read-model entry point.
Provenance: workbook-sheet-history-retirement.json. Other legacy sheet commands
and the tab-color clipboard behavior still require separate retirement work.
Performance optimization remains deferred.

Validation passes: all 1,727 session tests / 260 files, session and app production
builds, root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/sheets725-focused.log, .tmp/sheets725-session.log,
.tmp/sheets725-build.log, .tmp/sheets725-app.log and .tmp/sheets725-check.log.
The first focused launch used the repo root with a package-relative setup path
and could not load the setup file; the package-directory run above passes.
The latest full workspace/browser checkpoint remains 722. Complete legacy
retirement and final requirement review remain open.

## Increment 726 — sheet command clipboard correctness and tab-color retirement

Current sheet management commands left copied-range outlines visible after a
successful mutation. Eight regression cases failed before repair. Capture the
clipboard epoch when create/copy/move and raw sheet-management commands are
submitted, then dismiss only that epoch's outline in the committed publication.
Copied data remains available; rejected/unchanged commands and newer copies made
while queued or by subscribers retain their state. No browser effect moved into
session.

Migrated the legacy tab-color fixture to guarded current-session tests covering
normalization, clearing, invalid input, missing-sheet reads and exact history.
Removed the unused legacy tab-color reader/mutator, descriptor variant and parser
branch. Shared color derivation remains live. Source provenance and behavior
mapping: workbook-sheet-clipboard-retirement.json. Performance remains deferred.

Validation passes: all 1,742 session tests / 261 files, all 16 focused sheet DOM
tests / five files, session and app builds, root boundary/parity checks (871/871
reviewed), and git diff --check. Before-fix evidence: .tmp/sheets726-before.log
(eight failures, three passes). Final evidence: .tmp/sheets726-session-final.log,
.tmp/sheets726-dom.log, .tmp/sheets726-build.log, .tmp/sheets726-app.log and
.tmp/sheets726-check.log. The latest complete workspace/browser checkpoint is
still 722; this behavior repair has package and DOM coverage but does not claim
a new broad browser checkpoint or completion of legacy retirement.

## Increment 727 — retire the legacy sheet dispatcher and orphaned operations

Migrated the remaining three sheet-dispatch/switching fixtures into a guarded
current-session lifecycle test and three malformed-descriptor cases. Tests cover
initial and updated tab reads, creation, renaming, ordering, activation, deletion,
clipboard outline dismissal with retained data, deleted-sheet activation and
invalid name/identity/destination atomicity.

Removed the legacy descriptor union, parser, execute/dispatch methods and public
export. Removed the orphaned tab reader, hide/unhide, duplicate and move-or-copy
methods whose behavior migrated in 724–726. Removed the unused clipboard callback
from facet composition. Shared current sheet reads remain live. The surviving
add/remove/rename/move/activate methods still support legacy clipboard, formula
and object fixtures; the whole sheet facet is not yet retired. Source provenance:
workbook-sheet-dispatch-retirement.json. Performance remains deferred.

Validation passes: all 1,743 session tests / 262 files, session and app builds,
root boundary/parity checks (871/871 reviewed), and git diff --check. No source
callers remain for the retired APIs. The sheet module shrank from 429 to 190
lines. Final evidence: .tmp/sheets727-focused.log, .tmp/sheets727-session-final.log,
.tmp/sheets727-build-final.log, .tmp/sheets727-app.log and
.tmp/sheets727-check-final.log. Complete retirement and final requirement review
remain open; 722 remains the latest full workspace/browser checkpoint.

## Increment 728 — localized cross-sheet formula editing coverage

Replaced four legacy editing fixtures with six guarded current-session cases.
Space-containing and apostrophe-containing sheet names remain correctly quoted
while switching away from and back to the edit owner. French nested IF/SUM
references retain surrounding syntax; extending an exact named range uses its
name. Canonical stored formulas and numeric results match the original fixtures.
Draft navigation/picking preserves workbook/history; each commit has exact
document undo/redo, and reopening localized formula text adds no history step.

Current settings specify functionLanguage independently of locale. No UI language
state enters the session. Production logic is unchanged; surviving legacy editor
and sheet consumers still require migration. Provenance:
workbook-localized-reference-retirement.json. Performance remains deferred.

Validation passes: all 1,745 session tests / 263 files, session build, root
boundary/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/references728-focused.log, .tmp/references728-session.log,
.tmp/references728-build.log and .tmp/references728-check.log. This test-only
migration does not replace checkpoint 722's broad workspace/browser evidence.
Legacy retirement and final requirement review remain incomplete.

## Increment 729 — current cross-sheet cut and rejection coverage

Replaced four legacy fixtures with three guarded current-session cases for value
and validation movement, rich-cut validation rejection and source-relative
formula preservation. Successful cuts consume the cut clipboard and outline and
have one-step exact document undo/redo. Rejected transfers preserve both sheets,
borders, conditional formats, validation, selection, clipboard and history.
Pending/feedback session publications are allowed but must retain the identical
workbook snapshot throughout rejection. Fixture preparation also asserts that
each metadata command commits, so absent metadata cannot produce a false pass.

No production behavior changed. Remaining legacy clipboard/reference fixtures
continue to use the surviving sheet facet. Provenance:
workbook-cross-sheet-cut-retirement.json. Performance remains deferred.

Validation passes: all 1,744 session tests / 264 files, session build, root
boundary/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/cut729-focused.log, .tmp/cut729-session.log, .tmp/cut729-build.log and
.tmp/cut729-check.log. The full suite includes the final stronger fixture and
rejection-code assertions. Checkpoint 722 remains the latest full workspace and
browser run. Legacy retirement and final requirement review remain open.

## Increment 730 — validation dependencies and block transfer references

Migrated five more legacy transfer fixtures into the guarded current cross-sheet
transfer suite. Moving a validation owner preserves source-relative operands;
moving its precedent redirects the original owner's rule to the destination.
Both rules reject a subsequent invalid edit without workbook/history mutation.
Same-sheet and cross-sheet block cuts update internal and external formulas and
computed values. Copied formulas remain destination-relative and leave source
values intact. All successful transfers have one-step exact document undo/redo.

The full session suite passed with old and replacement fixtures together before
removal. Production code did not change. Source provenance:
workbook-cut-reference-retirement.json. Remaining legacy transfer fixtures and
final requirement review are still open. Performance remains deferred.

Validation passes: all 1,744 session tests / 264 files after retirement, session
build, root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/cut730-session-before.log (1,749 tests with both sets),
.tmp/cut730-session-final.log, .tmp/cut730-build.log and .tmp/cut730-check.log.
No new broad workspace/browser checkpoint is claimed; the latest remains 722.

## Increment 731 — retire the legacy sheet-creation wrapper

The final four legacy addSheet calls prepared chart, structural-reference, Pivot
formula and async-paste fixtures. They now create through their existing fixture
engine and explicitly activate through the surviving legacy sheet API. All domain
assertions remain. The async-paste fixture creates its destination before starting
preparation, so only sheet activation occurs while paste is pending; it no longer
confounds navigation cancellation with document creation.

Removed the orphaned legacy addSheet implementation and API, and consolidated
blank lines left by sheet-method retirement. Current creation/activation, coherent
publication, history and clipboard behavior retain current-session coverage from
724–727 and workbook-sheet-commands.test.ts. No current production behavior changed.
Provenance: workbook-sheet-creation-retirement.json. Performance remains deferred.

Validation passes: all 1,744 session tests / 264 files, session and app builds,
root boundary/parity checks (871/871 reviewed), and git diff --check. No callers
remain for the retired creation API. Evidence: .tmp/sheets731-session.log,
.tmp/sheets731-build.log, .tmp/sheets731-app.log and .tmp/sheets731-check.log.
Complete legacy retirement and final requirement review remain open; 722 remains
the latest broad workspace/browser checkpoint.

## Increment 732 — broad correctness checkpoint and deferred bundle measurement

Full npm test passes all builds/root checks and 11,559 tests / 1,609 files across
37 workspaces, including 969 app cases. All 193 compiled Bun.WebView tests /
12 groups / 3,005 assertions pass in a fresh sequential run after the workspace
suite. No product source changed during this checkpoint.

The initial browser run overlapped the build and had one grid/formula-bar startup
timeout before the exponentiation/percent exercise. The affected 82-case group
then passed, followed by the entire clean browser run. No timeouts were relaxed
and no product fix was inferred; the root cause is unproven. Preserve the failed
initial log .tmp/release732-browser.log and retry .tmp/release732-main-retry.log
alongside .tmp/release732-browser-final.log and .tmp/full-workspace-732.log.

The bundle-size measurement exits 1: 4,293,530 raw / 1,108,326 gzip JavaScript,
376 bytes above the unchanged total-gzip limit. All other size limits pass.
Recorded in workbook-deferred-performance.md; no optimization or budget increase
was made. Summary/inventory: workbook-acceptance-732.json. Ten legacy facets and
31 session files importing the old workbook remain; final retirement and the
architecture gate review are still incomplete.

## Increment 733 — retire the legacy sheet-removal wrapper

Migrated the final removeSheet caller: inserting a detached copied formula after
its source sheet is deleted. The guarded current test preserves quoted relative
translation, captured clipboard identity and dismissed outline, adding exact
one-step document undo/redo. The older private runtime-identity assertion is
replaced by public capture behavior plus the existing foreign-cut authority tests.

Removed the orphaned legacy removeSheet method and API. Current last-visible
rejection, active-sheet recovery and deletion history remain covered by the
sheet retirement suites. Only rename, move and activate methods remain in the
legacy sheet facet; its consumers still require migration. Provenance:
workbook-sheet-removal-retirement.json. Performance remains deferred.

Validation passes: all 1,744 session tests / 264 files, session and app builds,
root boundary/parity checks (871/871 reviewed), and git diff --check. No callers
remain for the deleted API. Evidence: .tmp/sheets733-focused.log,
.tmp/sheets733-session.log, .tmp/sheets733-build.log, .tmp/sheets733-app.log and
.tmp/sheets733-check.log. Checkpoint 732 remains the latest broad verification;
complete legacy retirement and final architecture review remain open.

## Increment 734 — table formulas through sheet rename and later growth

Migrated the table-specific rename fixture from object-structural-integrity to
two guarded current-session cases. Both calculated-column and custom-total
formulas follow the renamed sheet; existing rows and a later expanded row retain
the expected values. Exact document undo/redo covers rename and growth, table
and column identities remain stable, and document reload preserves the result.
The extra case renames to an apostrophe-containing name and checks escaped
qualifiers.

The old fixture's unrelated chart/Pivot/slicer objects were not asserted by this
case; their separate structural tests remain. Production behavior is unchanged.
Provenance: workbook-table-sheet-rename-retirement.json. Remaining chart/object
rename/move fixtures and the legacy sheet facet still require retirement.
Performance remains deferred.

Validation passes: all 1,745 session tests / 265 files, session build, root
boundary/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/table734-focused.log, .tmp/table734-session.log, .tmp/table734-build.log
and .tmp/table734-check.log. Checkpoint 732 remains the latest broad verification;
complete legacy retirement and final architecture review remain open.

## Increment 735 — seeded chart structural reference retirement

Migrated the complete four-seed chart structural suite to guarded current-session
APIs and removed chart-structural-seeded.test.ts. Seeds, axis/start generation,
fixture values and chart reference assertions are retained. Category, value, X,
bubble-size, series-name, chart-title and both axis-title references shift on
insertion and recover on deletion; sheet rename/reorder preserves definition,
resolved data, semantic values and hosting-sheet identity. Every mutation adds
one-step history and exact document undo/redo checks.

The current chart read model exposes category records and numeric point samples,
so the comparison helper projects those to the original expected arrays. Initial
fixture failures/type errors reflected the old read-model shape; adapting the
helper resolves them without product changes or weakened expectations. Current
commands use explicit axis mutations and stable sheet destination identities.
Full source/seeds and mapping: workbook-chart-structural-retirement.json. Other
legacy object/structural fixtures still remain. Performance remains deferred.

Validation passes: all 1,745 session tests / 265 files, session build, root
boundary/parity checks (871/871 reviewed), and git diff --check. Final evidence:
.tmp/chart735-focused-final.log, .tmp/chart735-session.log,
.tmp/chart735-build-final.log and .tmp/chart735-check.log. The earlier
.tmp/chart735-focused.log and .tmp/chart735-build.log preserve the initial
read-model migration errors. Checkpoint 732 remains the latest broad verification;
complete legacy retirement and final architecture review remain open.

## Increment 736 — neutral shared chart editor contracts

Renamed four shared SpreadsheetChart-prefixed types to ChartEditor-prefixed
contracts and exported them directly from their owning module through both root
and runtime public entries. Current editor/app imports no longer obtain these
contracts through the legacy sheet-object facade. Moved the engine-dependent
ChartEditorCommandContext into its sole legacy implementation module, leaving
shared chart command types dependent only on core.

No contract fields or mutation bodies changed. The current editor's separate
legacy sheet-object command union still requires retirement; this is not complete
chart-facade removal. Mappings and original context:
workbook-chart-contract-retirement.json. Performance remains deferred.

Validation passes: 10 current chart tests / two files and 25 legacy chart tests,
session and app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. No old type-name callers remain. Evidence:
.tmp/chart736-tests.log, .tmp/chart736-legacy-tests.log, .tmp/chart736-build.log,
.tmp/chart736-app.log and .tmp/chart736-check.log. Checkpoint 732 remains the latest
broad verification; complete legacy retirement and final architecture review are
still open.

## Increment 737 — explicit PivotChart conversion port

The current chart editor accepted the complete legacy sheet-object command union
but implemented only updateChartSpec with pivotChart:false. Replaced that port
with convertPivotChart(objectId), which submits the same existing current-session
conversion command with captured owner/revision. The panel button calls the
semantic method directly; it no longer constructs a legacy chart-spec mutation.
Current editor and panel contracts no longer import the legacy command union.

Existing conversion/source/presentation/history tests use the explicit method.
New checks reject a wrong object or disposed editor without snapshot mutation;
the panel submits its exact object id and honors disabled conversion. This is
contract retirement, not removal of the still-used legacy sheet-object facet.
Evidence mapping: workbook-chart-conversion-contract-retirement.json. Performance
remains deferred.

Validation passes: all 1,746 session tests / 265 files, nine focused current chart
tests / two files, 15 chart-panel DOM tests, session and app builds, root
boundary/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/chart737-tests.log, .tmp/chart737-dom.log, .tmp/chart737-session.log,
.tmp/chart737-build.log, .tmp/chart737-app.log and .tmp/chart737-check.log.
Checkpoint 732 remains the latest broad workspace/browser verification; these
focused results do not establish complete legacy retirement or product completion.

## Increment 738 — current object bindings across sheet history

Moved the last legacy sheet-reorder integration scenario to a guarded current
session test. It retains the table and worksheet filters, range Pivot source,
PivotTable, cross-sheet chart with title/category/series references, PivotChart
and slicer. Source/report rename and archive reorder preserve their complete
authored records and resolved chart semantics. Each operation restores exact
before/after documents on undo/redo; a current document reload retains the same
bindings and resolved data.

Removed the now-unused legacy moveSheet method, its document snapshot callback
and imports, and its test-only durable-reference helper. Rename and activation
remain in the old facet until their remaining callers migrate. Original test,
method, helper and assertion mapping: workbook-object-sheet-history-retirement.json.
The initial fixture used the wrong PivotChart source discriminator; replacing it
with the current pivotTableResult contract made the focused test pass. No product
fix or performance optimization was needed.

Validation passes: all 1,746 session tests / 266 files, session and app builds,
root boundary/parity checks (871/871 reviewed), and git diff --check. No legacy
session moveSheet callers remain. Evidence: .tmp/objects738-focused-final.log,
.tmp/objects738-session.log, .tmp/objects738-build-final.log,
.tmp/objects738-app.log and .tmp/objects738-check.log. The initial fixture failure
is retained in .tmp/objects738-focused.log. Checkpoint 732 remains the latest
broad workspace/browser verification. Legacy retirement and final product review
remain incomplete; performance remains deferred.

## Increment 739 — sheet-reference rename retirement

Moved the legacy sheet-qualified reference scenario to guarded current-session
coverage. It checks cell/named/conditional/validation formula rewriting, stable
named range and merge ownership, exact one-step undo/redo, current document reload,
calculated values, conditional color and validation rejection after the renamed
source changes. Parameterized names cover spaces and escaped apostrophes.

An explicit draft check records the current exact-revision contract: intervening
rename preserves unsaved text; committing that stale draft rejects without
changing document or history. The removed legacy method rewrote the draft text;
that behavior is not claimed as equivalent. Two remaining legacy Pivot test
renames only prepare fixtures before editing and now use their existing engine.
Removed the legacy rename method, state/history callbacks and unused state type.
Sheet activation remains until its callers migrate. Original sources and mapping:
workbook-sheet-reference-retirement.json. Performance remains deferred.

Validation passes: all 1,748 session tests / 267 files, three focused rename
cases, session and app builds, root boundary/parity checks (871/871 reviewed),
and git diff --check. No legacy session renameSheet callers remain. Evidence:
.tmp/rename739-focused-final.log, .tmp/rename739-session.log,
.tmp/rename739-build-final.log, .tmp/rename739-app.log and .tmp/rename739-check.log.
Checkpoint 732 remains the latest broad workspace/browser verification. Complete
legacy retirement and the final requirements audit remain open.

## Increment 740 — current Pivot formula reference generation

Migrated the five legacy Pivot formula-reference tests to guarded current-session
coverage and deleted the old suite. The source matrix, report anchor and row/column
axes remain the same. Tests cover detail and grand-total GETPIVOTDATA calculation,
French formula vocabulary and separators with a quoted cross-sheet anchor,
canonical stored input, header fallback, missing-function fallback and conversion
to an ordinary range while dragging. Cell lookup still uses report roles and
member coordinates rather than assuming output positions.

The replacement also verifies exact one-step document undo/redo for each committed
formula. It explicitly installs the current reference function pack or omits it
for fallback. Remaining legacy implementation callers are retained. Original
source and mapping: workbook-pivot-formula-reference-retirement.json. No production
behavior or performance target changed.

Validation passes: all 1,748 session tests / 267 files, the five focused replacement
cases, session build, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/pivot740-focused.log, .tmp/pivot740-session.log,
.tmp/pivot740-build.log and .tmp/pivot740-check.log. Production sources did not
change in this increment; checkpoint 732 remains the latest broad workspace and
compiled-browser verification. Legacy retirement and the final requirements audit
remain open, with performance deferred.

## Increment 741 — structural reference invariants on the current session

Migrated the remaining four legacy structural-reference cases and removed their
suite and sole-use helper. Row/column fixtures retain their exact ranges, formulas
and expected translated projections for cells, names, conditional formatting,
list validation and merges. Complete-source deletion checks REF/deletedRange
invalidation and merge removal rather than rebinding to shifted-in cells.

The current session uses sheet.spliceAxis and explicitly registers the aggregate
formula pack. Added complete-document, one-step undo/redo checks for each operation,
current document reload of invalidated references and calculated sum after inverse
deletion. Legacy imports are guarded against. Original sources and mapping:
workbook-structural-reference-retirement.json. No production behavior or performance
target changed; other legacy structural callers remain.

Validation passes: all 1,748 session tests / 267 files, four focused structural
cases, session build, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/structural741-focused.log,
.tmp/structural741-session.log, .tmp/structural741-build.log and
.tmp/structural741-check.log. Production sources did not change in this increment;
checkpoint 732 remains the latest broad workspace/browser verification. Complete
legacy retirement and the final requirements audit remain open.

## Increment 742 — current PivotChart session contracts

Migrated the three legacy PivotChart session cases and removed their old suite.
The current fixture retains the two-sheet data matrix, Pivot axes, measure and
report anchor. It verifies insertion and exact history, filtered field buttons,
resolved categories/values, report activation, source/series restrictions and
allowed title edits. A filtered surviving Pear series retains its semantic key
and color while a name edit preserves the hidden Apple series; undo/redo restores
exact complete documents.

Current source/category editor rejections reject promises, while unavailable
series operations return false. The initial focused test expected the old return
convention; the replacement now asserts the actual contract and unchanged
workbook/history. No production change was required. Original source and mapping:
workbook-pivot-chart-session-retirement.json. Remaining legacy sheet-object callers
are retained; performance remains deferred.

Validation passes: all 1,748 session tests / 267 files, three focused replacement
cases, session build, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/pivot742-focused-final.log,
.tmp/pivot742-session.log, .tmp/pivot742-build.log and .tmp/pivot742-check.log.
The initial assertion-contract failure is retained in .tmp/pivot742-focused.log.
Production sources did not change in this increment. Checkpoint 732 remains the
latest broad workspace/browser verification; complete retirement and final
requirements review remain open.

## Increment 743 — retire unused PivotChart session APIs

Removed unused legacy PivotChart insertion, field reads and report activation,
including command descriptors, parser/dispatch cases and exported types. The
renderer now uses the current WorkbookPivotChartFieldsReadModel public runtime
contract. Shared chart content uses the current report command in its DOM fixture
and disables field buttons with unavailable commands.

Build verification found a remaining obsolete PivotChart placement branch. Removed
it and moved its size/bounds assertions to the shared placement helper used by the
current renderer, plus an explicit current PivotChart insertion size assertion.
Legacy slicer/timeline placement remains in use. Original removed session sections
and mapping: workbook-pivot-chart-api-retirement.json. Performance remains deferred.

Validation passes: all 1,748 session tests / 267 files, all 396 renderer tests /
88 files, both shared-chart DOM tests, session/renderer/app builds, root
boundary/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/pivot743-session.log, .tmp/pivot743-renderer-final.log,
.tmp/pivot743-dom.log, .tmp/pivot743-build.log,
.tmp/pivot743-renderer-build-final.log, .tmp/pivot743-app-final.log and
.tmp/pivot743-check-final.log. Initial renderer/app build failures are retained in
.tmp/pivot743-renderer-build.log and .tmp/pivot743-app.log. No old PivotChart
session API/type/descriptor callers remain in session, renderer or app production
code. Checkpoint 732 remains the latest broad workspace/browser verification;
complete legacy retirement and the final requirements audit remain open.

## Increment 744 — broad correctness checkpoint

Full npm test passes all builds/root checks and 11,564 tests / 1,612 files across
37 workspaces, including 970 app tests. The finished production build then passes
all 193 compiled-browser release tests / 12 groups / 3,005 assertions in one
sequential run. No retries or product-source changes were needed during this
checkpoint. Evidence: .tmp/full-workspace-744.log, .tmp/release744-browser.log and
workbook-acceptance-744.json.

Bundle verification exits 1 only for total gzipped JavaScript: 1,108,262 bytes,
312 bytes above the unchanged 1,107,950 budget. Raw JavaScript totals 4,293,390
bytes; other limits pass. Updated workbook-deferred-performance.md with the
measurement and .tmp/bundle744.log. Optimization remains deferred.

Inventory still shows ten legacy session facets and 31 non-test session files
importing the old workbook package. Retired chart APIs no longer have callers,
but this checkpoint does not establish full legacy retirement or final schema,
adapter and preparation-boundary verification. Those requirements remain open.

## Increment 745 — retire legacy chart value formatting

Removed the unused legacy getChartValueDisplayFormat and formatChartValue APIs
and private display-format scanning method. Their only caller was a legacy test.
The current chart-overlay test now retains both original source values/formats
and checks the rendered labels 1,200.00 and 2,400.00 alongside explicit axis-format
behavior, with legacy workbook/root-session imports guarded against.

The source-sheet helper remains used by other legacy editor reads. Build checking
also identified a ResolvedChartData type import still needed by another helper;
it was restored. Original test/methods and mapping:
workbook-chart-label-format-retirement.json. This removes obsolete implementation;
current formatting behavior and performance targets are unchanged.

Validation passes: all 1,747 session tests / 267 files, all 396 renderer tests /
88 files, session/renderer/app builds, root boundary/parity checks (871/871
reviewed), and git diff --check. Evidence: .tmp/chart745-session.log,
.tmp/chart745-renderer.log, .tmp/chart745-build-final.log,
.tmp/chart745-renderer-build-final.log, .tmp/chart745-app-final.log and
.tmp/chart745-check.log. Initial missing-type build failures remain in the logs
without the -final suffix. Checkpoint 744 remains the latest broad verification;
legacy retirement and final requirements review remain open.

## Increment 746 — chart range helper retirement

Moved parsing/formatting and reference-highlight assertions out of the legacy chart
mutation test into a guarded current editor test. Removed the unused legacy parser
and highlight methods, their range type/imports, and the public formatter exposure.
The formatter remains private for still-used legacy editor reads. The surrounding
source mutation scenario retains an explicit range fixture.

Current draft highlights use normalized corner cells and dashed styling instead
of enumerating every cell with caller-supplied colors. The replacement verifies
both original ranges, labels and worksheet identity, plus unchanged workbook and
history. Existing current reference tests cover solid sources, disjoint areas and
bounded reads. Original fragments and mapping: workbook-chart-range-helper-retirement.json.
An initial missing brace in the new fixture was corrected before its passing run;
no product behavior or performance target changed.

Validation passes: all 1,748 session tests / 268 files, focused helper coverage,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/chart746-focused-final.log,
.tmp/chart746-session.log, .tmp/chart746-build.log, .tmp/chart746-app.log and
.tmp/chart746-check.log. The initial fixture parse error remains in
.tmp/chart746-focused.log. Checkpoint 744 remains the latest broad verification;
legacy retirement and final requirements review remain open.

## Increment 747 — current chart editor history

Moved the legacy chart-editor history scenario to a guarded current-session test.
It retains the Month/Revenue fixture and verifies title, orientation, chart type
and series color edits through current editor ports. Every command adds one undo
step, and undo/redo restores the complete document and editor read model, extending
the old field-only history assertions. Each scenario resets to its baseline before
the next command; default presentation is compared to the captured current model.
Original test and mapping: workbook-chart-history-retirement.json.

Removed the old test; still-used legacy implementation methods remain. No product
behavior or performance target changed.

Validation passes: all 1,748 session tests / 269 files, the focused replacement
scenario, session build, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/chart747-focused.log, .tmp/chart747-session.log,
.tmp/chart747-build.log and .tmp/chart747-check.log. Checkpoint 744 remains the
latest broad verification; legacy retirement and final requirements review remain
open.

## Increment 748 — cross-sheet reference deletion

Moved the legacy cross-sheet row-deletion scenario to the guarded current structural
suite, adding its column-axis counterpart. A removed single-cell reference becomes
REF; a partially surviving SUM range shrinks to A1:A1 and evaluates to 10. Each
operation adds one history step, restores complete before/after documents and the
original value 20 on undo, and survives current document reload.

The interrupted focused run completed successfully and was polled rather than
restarted. Removed the old scenario and its last sheet-activation calls in the
legacy integration suite. Other callers still use that facet. Original source and
mapping: workbook-cross-sheet-deletion-retirement.json. No production behavior or
performance target changed.

Validation passes: all 1,749 session tests / 269 files, six focused structural
cases, session build, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/structural748-focused.log,
.tmp/structural748-session.log, .tmp/structural748-build.log and
.tmp/structural748-check.log. Checkpoint 744 remains the latest broad verification;
legacy retirement and final requirements review remain open.

## Increment 749 — filter structure and visibility

Moved two legacy integration cases to guarded current-session tests. They retain
the Open/Closed fixtures, criterion and exact filtered-row maps. Inserting a blank
row expands the filter and filters out the new blank; inverse deletion restores
its range and visibility. Deleting the last filtered column removes the filter
and releases filtered rows. Added exact one-step document/visibility history and
current document reload for both workflows.

An extra inverse-command document assertion initially expected reused evaluation
time/randomSeed. Ordinary commands capture fresh evaluation inputs, so that
comparison now allows only those fields; every undo/redo comparison stays exact.
No product fix was needed. Original cases and mapping:
workbook-filter-structure-retirement.json. Performance remains deferred.

Validation passes: all 1,749 session tests / 270 files, both focused replacement
cases, session build, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/filter749-focused-final.log,
.tmp/filter749-session.log, .tmp/filter749-build.log and .tmp/filter749-check.log.
The initial inverse-command evaluation mismatch is retained in
.tmp/filter749-focused.log. Checkpoint 744 remains the latest broad verification;
legacy retirement and final requirements review remain open.

## Increment 750 — column selection structural edits

Moved two legacy column-edit scenarios to guarded current-session coverage. An
explicit one-column selection shifts the original width, merged range and SUM
reference by one column. A second case exercises actual header selection, which
expands across the merged span and therefore inserts two columns. The original
fixture used explicit selection; the initial replacement assumed header selection
was equivalent, and now both paths are tested. No selection behavior was changed.

Active-cell deletion retains selection, moves the surviving input and shrinks the
same-sheet SUM range. All three cases verify one-step exact document and selection
undo/redo. Original cases and mapping: workbook-column-selection-retirement.json.
Performance remains deferred.

Validation passes: all 1,750 session tests / 271 files, three focused replacement
cases, session build, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/columns750-focused-final.log,
.tmp/columns750-session.log, .tmp/columns750-build.log and .tmp/columns750-check.log.
Initial selection-assumption failures remain in .tmp/columns750-focused.log and
.tmp/columns750-selection.log. Checkpoint 744 remains the latest broad verification;
legacy retirement and final requirements review remain open.

## Increment 751 — localized editor reopening

Replaced two legacy integration cases with three guarded current-session tests.
Canonical formulas reopen using independently selected French/English vocabulary
and decimal-comma separators, and unchanged formula commits preserve history.
Dates reopen in the changed locale without mutating the workbook. Recommitting
records the localized authored spelling while preserving the date value; exact
document undo/redo covers both recommit and locale changes. The initial extra
no-op expectation for date recommit was incorrect because input spelling changes.
No product behavior or performance target changed. Original cases and mapping:
workbook-localized-edit-retirement.json.

Validation passes: 1,751 session tests / 272 files, three focused cases, session
build, root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/locale751-focused-verified.log, .tmp/locale751-session.log,
.tmp/locale751-build.log and .tmp/locale751-check.log. Initial assumptions remain
recorded in .tmp/locale751-focused.log and .tmp/locale751-focused-final.log.
Checkpoint 744 remains the latest broad verification. Legacy retirement and
final requirements review remain open; performance optimization stays deferred.

## Increment 752 — decimal and localized date autofill

Replaced three legacy integration cases with guarded current-runtime tests through
the semantic autofill read model and command. Original decimal, US date and GB
date inputs, generated input spelling and numeric serial values are preserved.
Added selection expansion, single-step exact document/selection undo and redo,
and native document reload checks. No product behavior changed. Original cases
and coverage mapping: workbook-series-autofill-retirement.json.

All 1,751 session tests / 273 files pass, along with the three focused cases,
session build and root boundary/parity checks (871/871 reviewed). git diff --check
passes. Evidence: .tmp/series752-focused-final.log, .tmp/series752-session.log,
.tmp/series752-build-final.log and .tmp/series752-check.log. Initial test API
wiring mistakes are retained in .tmp/series752-focused.log and
.tmp/series752-build.log. Broad checkpoint 744 remains authoritative; final
legacy retirement and architecture acceptance remain open. Performance stays
deferred in workbook-deferred-performance.md.

## Increment 753 — date-order stability and autofill correction

Migrated the legacy slash-date settings case to current session coverage, including
exact settings history, editor reopening, autofill history and native reload.
The original February 1 value remains serial 45323 after switching to dmy. Current
records retain authored input while the editor presents 1/2/2024; the old engine
rewrote input on settings changes. Mapping: workbook-date-order-retirement.json.

This exposed a product bug: autofill parsed old literal input under new settings.
A daily February sequence could become a monthly sequence after switching date
order; numeric sequences could repeat after switching decimal separators. Autofill
now reads stored numeric values and temporal kinds and formats generated values
with current settings. Text and mixed numeric/temporal lanes still repeat.

Both defects were reproduced in .tmp/date753-repro.log. The first fix unnecessarily
converted already-numeric values through the backend; the full suite caught this
in numeric-backend-runtime.test.ts (.tmp/date753-runtime.log). The final fix uses
the stored numeric value directly, retaining captured backend arithmetic. All 21
focused runtime tests pass (.tmp/date753-focused-final.log). No performance
optimization or benchmark change was made.

Final validation passes: 3,889 runtime tests / 806 files, 1,751 session tests /
274 files, runtime/session/app builds, root boundary/parity checks (871/871
reviewed), and git diff --check. Evidence: .tmp/date753-runtime-final.log,
.tmp/date753-session-final.log, .tmp/date753-build-final.log and
.tmp/date753-check-final.log. The Vite large-chunk warning remains part of the
deferred performance review; no timing or bundle budget was relaxed. Broad
compiled-browser checkpoint 744 remains the latest; final retirement and
architecture acceptance are still open.

## Increment 754 — autofill validation atomicity

Replaced four legacy integration cases with guarded current-session tests. Partial
validation coverage tiles into alternating rows while uncovered destination rules
are cleared and absolute list sources remain fixed. The original 5,000-row fixture
retains two rules with one coalesced destination range, one published committed
workbook snapshot and one history entry. Rejected numeric series preserve workbook
identity, destination content/rules, selection and history. Successful fills verify
exact document/selection undo-redo and native reload. Original cases and mappings:
workbook-autofill-validation-retirement.json. No timing assertions or optimization
changes were introduced.

Validation passes: four focused cases, all 1,751 session tests / 275 files, session
build, root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/fill754-focused-verified.log, .tmp/fill754-session.log,
.tmp/fill754-build-final.log and .tmp/fill754-check.log. Initial rule-kind fixture
error is retained in .tmp/fill754-focused.log and .tmp/fill754-build.log. Broad
checkpoint 744 remains the latest; final legacy retirement and architecture
acceptance remain open. Performance remains deferred.

## Increment 755 — autofill validation reference boundaries

Replaced six legacy custom-validation cases with current-session coverage. Four
directional fills preserve the original named/absolute references, projected
formula and anchor, destination range and rejection of invalid edits. Upward and
leftward boundary cases preserve valid references even when the displayed anchor
contains #REF. Unlike the old engine's split destination rules, current records
retain one destination rule with the original formula basis and per-cell copy
bindings. Tests assert those bindings and verify every valid destination rejects
2 and accepts 1.0. Each fill also checks exact single-step document/selection
history and native reload. Original cases and representation differences are in
workbook-autofill-reference-retirement.json. No product behavior changed.

Validation passes: six focused cases, all 1,751 session tests / 276 files, session
build, root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/ref755-focused-final.log, .tmp/ref755-session.log,
.tmp/ref755-build-final.log and .tmp/ref755-check.log. Initial legacy-partition
assumptions and retained binding inspection are in .tmp/ref755-focused.log and
.tmp/ref755-boundary.log. Broad checkpoint 744 remains the latest; legacy autofill
still has callers and is not yet removable. Performance optimization remains
deferred, and final architecture acceptance remains open.

## Increment 756 — legacy selection autofill implementation removed

Migrated the remaining four integration scenarios and two complete cell-transfer
scenarios. Current tests retain exact formula/series results, numeric validation
operands, clipped anchors, formatting, hyperlinks, notes, borders and conditional
formats, plus single-step history and native reload. Copied comments receive fresh
IDs; immutable sharing replaces legacy mutable clone-identity requirements.
Conditional formats retain original formula text and copy bindings, with explicit
destination changes proving correct per-cell evaluation. Original fixtures and
contract mapping: workbook-autofill-api-retirement.json.

Removed autofillTo and getAutofillPlan from the legacy selection API and deleted
its complete autofill implementation and supporting imports/helpers: 223 lines
removed from selection-session.ts, including its direct old-workbook dependency.
The remaining legacy selection behavior is still present. Repository source
search finds no autofillTo or selection.getAutofillPlan callers.

Validation passes: 13 formula/series focused cases, two transfer cases, all 1,751
session tests / 276 files, session/app builds, root boundary/parity checks
(871/871 reviewed), and git diff --check. Evidence: .tmp/fill756-focused.log,
.tmp/fill756-transfer-final.log, .tmp/fill756-session.log, .tmp/fill756-build.log
and .tmp/fill756-check.log. Initial raw-formula representation assumptions remain
in .tmp/fill756-transfer.log. No performance optimization was attempted; Vite's
large-chunk warning remains deferred. Broad checkpoint 744 remains the latest,
and full legacy retirement/final architecture acceptance remain open.

## Increment 757 — legacy selection read model and history wiring

Moved the two formula-bar/name-box integration fixtures onto guarded current
read models. Coverage retains initial and rectangular labels, exact named range
matching, active cell/selection coordinates, committed text and editable drafts.
Additional assertions cover cancellation without workbook/history mutation,
immutable captured labels and worksheet-scoped names across sheet switches.
Original cases: workbook-selection-label-retirement.json.

Removed the legacy SpreadsheetSelectionReadModel export and unused getModel,
getLabel, getNameBoxLabel, getActiveCell, getActiveCellData, getActiveCellLabel and
hasSingleRange methods. Selection context now requests only engine, state and
clipboard-overlay services from the shared kernel; unused document/range history
callbacks were removed from its interface and composition. Existing navigation,
selection mutation, bounds and internal focus APIs remain for actual callers.

Validation passes: two focused cases, all 1,751 session tests / 277 files,
session/app builds, root boundary/parity checks (871/871 reviewed), source search
for removed callers and git diff --check. Evidence: .tmp/selection757-focused.log,
.tmp/selection757-session.log, .tmp/selection757-build.log and
.tmp/selection757-check.log. Current production behavior is unchanged. Broad
checkpoint 744 remains the latest; final retirement/architecture acceptance
remain open and performance optimization remains deferred.

## Increment 758 — full verification checkpoint

A fresh complete npm test passes all builds, root checks (871/871 reviewed parity
mappings), and 11,571 tests / 1,623 files / 37 workspaces, including 970 app tests.
After the finished build, all twelve compiled-browser groups pass sequentially:
193 tests / 3,005 assertions, no failures or retries. Evidence is retained in
.tmp/full-workspace-758.log, .tmp/release758-browser.log and
workbook-acceptance-758.json. No product source changed during this checkpoint.

The updated inventory has 30 non-test session files importing the legacy workbook
and ten legacy facets. The old selection autofill implementation and selection
read model are gone, but broader source retirement and final architecture review
remain open. Total JavaScript is 4,293,077 raw / 1,108,153 gzip bytes: 203 bytes
over the unchanged gzip budget, with all other size limits passing. The explicit
bundle check exits 1 (.tmp/bundle758.log); the gap is deferred in
workbook-deferred-performance.md, not presented as a passing performance gate.

## Increment 759 — legacy formula-bar display API

Removed the unused legacy getFormulaBarDisplayValue implementation and its
clipboard import after current display/draft/name-box/localized-edit coverage
was verified. Migrated the remaining public argument-separator test to six
current formula-bar dialect cases: en-US/fr-FR defaults, independent English/
French function vocabularies, and explicit decimal-separator overrides. Editing
retains the dialect without mutating workbook or history. The separator helper
is now private because legacy editor internals still need it; the public API
entry was removed. Original fixture and mapping: workbook-formula-bar-api-retirement.json.

Validation passes: 12 focused cases, all 1,756 session tests / 277 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Logs: .tmp/editor759-focused.log, .tmp/editor759-session.log,
.tmp/editor759-build.log and .tmp/editor759-check.log. Current behavior and
performance targets are unchanged. Broad checkpoint 758 remains the latest;
legacy editor retirement and final architecture acceptance remain open.

## Increment 760 — legacy formula-assist read model

Migrated four legacy selection/keyboard/signature cases into three guarded
current-session behavioral cases. Tests retain SUM selection/application, arrow
cycling, Escape dismissal, Tab application, SUBTOTAL option navigation and exact
109 argument replacement/caret placement. Current options are validated rather
than storing arbitrary legacy indices; typing reopens dismissed completion.
Draft work preserves workbook/history. Original cases and explicit state-policy
differences: workbook-formula-assist-api-retirement.json.

Removed getFormulaAssistModel, its legacy model types and public exports. The
getFormulaAssistState helper/type remain private for remaining legacy keyboard
behavior. No current product behavior changed.

Validation passes: three focused cases, all 1,755 session tests / 278 files,
session/app builds, root boundary/parity checks (871/871 reviewed), removed-API
source search and git diff --check. Evidence: .tmp/assist760-focused.log,
.tmp/assist760-session.log, .tmp/assist760-build.log and .tmp/assist760-check.log.
Broad checkpoint 758 remains the latest; legacy editor/source retirement and
final architecture acceptance remain open. Performance optimization stays deferred.

## Increment 761 — legacy reference text segments

Migrated the Sales/A1 reference-text fixture to guarded current editor/read models.
It preserves labels, worksheet binding, exact text/color segments and immutable
captured drafts. Named ranges now expose endpoints rather than eagerly enumerating
every covered cell; existing multi-area and bounded-read cases also pass with
legacy imports blocked. Mapping: workbook-formula-segments-retirement.json.

Removed getFormulaRefTextSegments and its FormulaRefTextSegment type/export. The
cell editor surface consumes the current WorkbookEditorReadModel segment type
through the app session facade. Initial direct runtime import was rejected by
the boundary checker; the corrected wiring preserves that facade contract.

Validation passes: three focused editor cases, all 1,755 session tests / 278 files,
eight editor DOM tests, session/app builds, final root boundary/parity checks
(871/871 reviewed), and git diff --check. Evidence: .tmp/segments761-focused.log,
.tmp/segments761-session.log, .tmp/segments761-dom.log, .tmp/segments761-build.log,
.tmp/segments761-build-final.log and .tmp/segments761-check-final.log. Initial
boundary rejection remains in .tmp/segments761-check.log. Broad checkpoint 758
remains the latest; current UI behavior is unchanged. Legacy reference extraction
and other editor behavior remain for remaining callers; final retirement and
architecture acceptance stay open. Performance optimization remains deferred.

## Increment 762 — structured-reference highlights and extractor retirement

Migrated three legacy structured-highlight fixtures: current-row/explicit columns,
special column names with multi-column spans, and hidden-header visibility. Current
references use two endpoints, including identical endpoints for single cells,
while retaining exact labels and worksheet binding. Original cases and mapping:
workbook-structured-highlights-retirement.json.

The hidden-header fixture exposed an actual runtime mismatch: implicit references
recognized cells in a hidden header, and explicit All/Headers highlights included
the hidden header region. read-formula-references now resolves the table and clips
only its highlight to visible bounds, rejecting implicit membership outside those
bounds. A runtime regression proves explicit hidden-header formulas still evaluate
the header value, and prior snapshots retain their original highlight results.
Initial failures, including endpoint representation differences, are retained in
.tmp/refs762-focused.log.

Removed getFormulaRefs and its legacy named/structured highlight resolver helpers
and imports. Formula editing/reference insertion remains for other callers.
Validation passes: three migrated session cases, three focused runtime reference
cases, all 3,890 runtime tests / 806 files, all 1,755 session tests / 279 files,
runtime/session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/refs762-runtime-focused.log,
.tmp/refs762-focused-final.log, .tmp/refs762-runtime.log, .tmp/refs762-session.log,
.tmp/refs762-build.log and .tmp/refs762-check.log. Broad checkpoint 758 remains the
latest. Final source retirement and architecture acceptance remain open;
performance optimization is deferred.

## Increment 763 — autocomplete read API boundary

Migrated the original current-row Qty and explicit SalesData autocomplete flow
with exact suggestion kinds/labels/details, continuation behavior, inserted text
and caret positions. SUM completion now also asserts its exact caret in current
coverage. Suggestion application preserves workbook and history. Original two
fixtures and mapping: workbook-autocomplete-read-api-retirement.json.

Removed the final public autocomplete/signature read getters and signature-option
type exports. The three getter implementations and two types are now private to
the remaining legacy editor mutation/keyboard implementation. Current app behavior
is unchanged; this does not claim the whole editor facet is retired.

Validation passes: four focused cases, all 1,754 session tests / 280 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/complete763-focused.log,
.tmp/complete763-session.log, .tmp/complete763-build.log and
.tmp/complete763-check.log. Broad checkpoint 758 remains the latest; final source
retirement and architecture acceptance remain open. Performance remains deferred.

## Increment 764 — legacy editor command dispatcher removed

Migrated typed-text and descriptor-dispatch fixtures onto explicit current session
methods. Coverage retains numeric 50 from successive text input, draft/caret
updates, clipboard-outline dismissal with clipboard data preserved, commit and
no-active-edit no-op, and exact document undo/redo. Invalid assist choices now
follow current validation rather than storing arbitrary indices. Original cases
and mapping: workbook-editor-dispatch-retirement.json.

Removed execute/dispatch, SpreadsheetEditorCommand/Result exports and the entire
legacy descriptor parser. Direct editor methods still have consumers and remain.
No current production behavior changed.

Validation passes: two focused cases, all 1,754 session tests / 281 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/editor764-focused.log, .tmp/editor764-session.log,
.tmp/editor764-build.log and .tmp/editor764-check.log. Broad checkpoint 758 remains
the latest; full source retirement and architecture acceptance remain open.
Performance optimization stays deferred.

## Increment 765 — unused legacy formula-assist subsystem removed

After the earlier caller migrations, the old completion/signature application,
keyboard handler, index setters, read helpers and assist-options construction
formed an unused subsystem. Removed fifteen methods, their API declarations,
four types and obsolete imports (267 lines of captured declarations/implementations).
Original removed source and hash are retained in workbook-legacy-assist-removal.json.
Current formula assist continues through workbook/session/interaction APIs. Small
legacy state-reset helpers remain because ordinary editing still invokes them.

Validation passes: all 1,754 session tests / 281 files, session/app builds, root
boundary/parity checks (871/871 reviewed), removed-API source search and
git diff --check. Existing current assist, structured completion and editor
regressions all ran as part of the full session suite. Evidence:
.tmp/assist765-session.log, .tmp/assist765-build.log and .tmp/assist765-check.log.
No product behavior or performance targets changed. Broad checkpoint 758 remains
the latest; remaining legacy editor/state consumers and final architectural
acceptance remain open. Performance optimization remains deferred.

## Increment 766 — ordinary editing lifecycle coverage migrated

Replaced six legacy editing cases with four guarded current-session regressions
and the existing numeric-50 typed-input case. Coverage includes caret insertion,
nonempty selection replacement, immutable captured drafts, multiline literal
commit with exact undo/redo, finishing formula-reference picking when typing,
and cancellation followed by a fresh editor selection. Draft-only operations
preserve workbook identity and history. Current cancellation removes the nullable
edit draft; explicit beginEdit precedes insertEditText. Original removed tests,
hashes and contract mapping are in workbook-editing-lifecycle-retirement.json.
No current production behavior changed.

Validation passes: four focused cases, all 1,752 session tests / 282 files,
session build, root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/edit766-focused.log, .tmp/edit766-session.log,
.tmp/edit766-build.log and .tmp/edit766-check.log. Broad checkpoint 758 remains
the latest. Remaining legacy consumers and final architecture acceptance remain
open; performance optimization stays deferred in workbook-deferred-performance.md.

## Increment 767 — reference commands and legacy caret API

Migrated eight legacy formula-reference cases into seven guarded current-session
cases. They preserve original leading-plus normalization, reverse keyboard ranges,
French vocabulary/separators, successive reference insertion, current-row table
references and whole-column table sums. Each commit now verifies one history entry
and exact document undo/redo. Original removed source, hashes and mappings are in
workbook-reference-command-retirement.json. Removed the legacy setEditorSelection
API and its private state setter after their last consumer migrated. Other reference
helpers still support legacy navigation and remain.

Validation passes: seven focused cases, all 1,751 session tests / 283 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/refs767-focused.log, .tmp/refs767-session.log,
.tmp/refs767-build.log and .tmp/refs767-check.log. No current production behavior
changed. Broad checkpoint 758 remains the latest; remaining source retirement and
final architecture acceptance are open. Performance optimization remains deferred.

## Increment 768 — obsolete legacy assist state removed

Removed formulaAutocompleteIndex and formulaSignatureOptionIndex from six legacy
session/facet state contracts, initialization/reset patches and snapshot equality.
Following the assist subsystem retirement, these fields were only initialized or
reset to -1; no test or production consumer read them. Removed the six now-unused
reset methods in the legacy session/editor. Current runtime editing and formula
assist state remain separate and unchanged. Captured removed source (91 lines
across 35 fragments) and hashes are in workbook-legacy-assist-state-removal.json.

Validation passes: all 1,751 session tests / 283 files, session/app builds, root
boundary/parity checks (871/871 reviewed), repository search proving no remaining
old field references outside excluded artifacts, and git diff --check. Evidence:
.tmp/state768-session.log, .tmp/state768-build.log and .tmp/state768-check.log.
Broad checkpoint 758 remains the latest; source retirement and final architecture
acceptance remain open. Performance optimization remains deferred.

## Increment 769 — legacy text insertion retired

Migrated the last legacy insertText consumer: typing numeric 5 followed by history
commands. The guarded current regression verifies enabled undo/redo descriptors,
numeric value, and exact document restoration. Existing current tests cover
successive text insertion, caret replacement and formula-reference termination.
Removed legacy insertText and its private clampSelection helper. Reference insertion,
extension and finish remain needed by legacy navigation but are now private rather
than public editor methods. Removed source/hashes and coverage mapping are in
workbook-editor-input-retirement.json.

Validation passes: three focused editor-command cases, all 1,751 session tests /
283 files, session/app builds, root boundary/parity checks (871/871 reviewed),
source caller search and git diff --check. Evidence: .tmp/input769-focused.log,
.tmp/input769-session.log, .tmp/input769-build.log and .tmp/input769-check.log.
No current production behavior changed. Broad checkpoint 758 remains the latest;
remaining legacy consumers and final architecture acceptance remain open.
Performance optimization remains deferred.

## Increment 770 — editor movement and double-click retirement

Migrated three legacy editing cases to two guarded current interaction cases and
one actual grid DOM regression. Grid Enter opens editing and commits 42 with downward
movement. Table-tail Tab commits 3 and expands SalesData atomically, with exact
workbook/selection undo and redo. A complete pointer/down-up/double-click sequence
opens B2's existing hello text and focuses the DOM editor without changing workbook
or history. Removed commitEditAndMove/doubleClickCell and their unused editor
movement/table-tab context wiring. Original source and hashes are retained in
workbook-edit-navigation-retirement.json. No current product behavior changed.

Validation passes: two focused interaction cases, all 1,748 session tests / 283
files, all 93 interaction tests / 14 files, all 60 grid DOM cases, session/interaction/
app builds, root boundary/parity checks (871/871 reviewed), and git diff --check.
Evidence: .tmp/edit770-focused.log, .tmp/edit770-dom.log,
.tmp/edit770-session.log, .tmp/edit770-interaction.log, .tmp/edit770-build.log and
.tmp/edit770-check.log. Broad checkpoint 758 remains the latest; source retirement
and final architectural acceptance remain open. Performance optimization remains
deferred.

## Increment 771 — navigation migration and visible header anchors

Migrated eight legacy navigation cases into six guarded current-session cases,
covering directional/Shift selection, hidden columns, spill children, crossing
merges and shrinking mixed merged selections. Three additional row/column/all-header
regressions exposed and fix a product gap: header selection anchored at hidden axis
zero. It now selects a visible active cell on the header's unconstrained axis and
keeps semantic selection focus aligned, while retaining the full selected range.
The helper skips hidden/filtered axes and collapsed groups; a wholly hidden axis
retains its valid original index. Explicit Go To retains the requested address;
arrow navigation skips hidden cells. No workbook/history mutation is introduced.

Removed legacy selection navigate/enterFromGrid, direction deltas and their editor
callbacks after caller migration. Legacy editor reference helpers can now be
reviewed for further retirement. Original cases/hashes and the contract difference
are retained in workbook-navigation-retirement.json.

Validation passes on final source: all 1,749 session tests / 284 files (including
nine navigation regressions), all 93 interaction tests / 14 files, 60 grid DOM
cases, session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/nav771-session-final.log,
.tmp/nav771-interaction-final.log, .tmp/nav771-dom-final.log,
.tmp/nav771-build-final.log and .tmp/nav771-check-final.log. The initial hidden-Go-To
expectation failure is retained in .tmp/nav771-focused.log; it distinguishes the
explicit-address contract from the header bug. Broad checkpoint 758 remains the
latest; final acceptance and source retirement remain open. Performance remains
deferred.

## Increment 772 — unused legacy reference picker removed

With the navigation and direct-reference consumers migrated, removed the old
reference picker, insertion/extension serializers, label helpers and dialect helper.
Also removed five obsolete reference fields across legacy session/facet contracts,
default/reset patches and snapshot equality, plus the unused 135-line legacy Pivot
reference builder. Captured source and hashes (446 removed source lines) are in
workbook-legacy-reference-removal.json. Current reference picking, structured labels,
Pivot references and immutable editor state are unchanged. The remaining old editor
is 201 lines and still serves consumers of basic editing/validation.

Validation passes: all 1,749 session tests / 284 files, session/app builds, root
boundary/parity checks (871/871 reviewed), source search confirming no remaining
retired picker/state references in packages/apps, and git diff --check. Evidence:
.tmp/ref772-session.log, .tmp/ref772-build.log and .tmp/ref772-check.log. Broad
checkpoint 758 remains the latest; remaining source retirement and final architecture
acceptance are open. Performance optimization remains deferred.

## Increment 773 — edit history and merge-anchor contracts migrated

Migrated three remaining legacy editor/history cases to guarded current tests:
hello text undo/redo, A1 changing 2 to 5 with dependent A1*3 recalculating 6 to 15
and back, and selecting covered B1 then opening merged A1's text. History now
checks exact documents and calculated values rather than the old internal cell
history tag. Original cases, hashes and contract mapping are retained in
workbook-edit-history-retirement.json.

Removed unused legacy setEditValue and three unused editor context callbacks
(clipboard dismissal and document-history wrappers), including composition wiring.
Cell-input history and basic legacy editing remain for their existing consumers.
No current production behavior changed.

Validation passes: three focused cases, all 1,749 session tests / 285 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/history773-focused.log,
.tmp/history773-session.log, .tmp/history773-build.log and
.tmp/history773-check.log. Broad checkpoint 758 remains the latest; remaining
source retirement and final acceptance remain open. Performance remains deferred.

## Increment 774 — history clipboard-outline correctness

Migrating the original numeric-123 undo/redo case exposed a current-session gap:
successful history movement left the copied-cell outline visible. Undo and redo
now dismiss the submitted outline only after a committed outcome, retaining
clipboard data and checking its epoch so newer synchronous/subscriber copies
survive. Empty history preserves snapshot identity. Explicit outline dismissal
also has guarded coverage. Seven current regressions replace two old cases;
original source/hashes and mapping are in workbook-history-clipboard-retirement.json.
The initial failing reproduction is retained in .tmp/history774-focused.log.

Validation passes: seven focused cases, all 1,754 session tests / 286 files,
93 interaction tests / 14 files, 60 grid DOM cases, session/app builds, root
boundary/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/history774-focused-final.log, .tmp/history774-session.log,
.tmp/history774-interaction.log, .tmp/history774-dom.log,
.tmp/history774-build.log and .tmp/history774-check.log. Broad checkpoint 758
remains the latest; remaining source retirement and final acceptance remain open.
Performance optimization remains deferred.

## Increment 775 — fresh full-workspace and compiled-browser checkpoint

After the editing/navigation migrations and header/history correctness fixes,
ran npm test from the root without source changes: all configured builds/root
checks and 11,578 tests / 1,633 files / 37 workspaces pass, including 971 app tests.
Then ran all twelve compiled-browser groups sequentially against the completed
build: 193 tests / 3,005 assertions pass with zero failures and no retries.
Evidence: .tmp/full-workspace-775.log, .tmp/release775-browser.log and
workbook-acceptance-775.json. This supersedes broad checkpoint 758.

The source inventory records 29 non-test session files importing the old workbook
and ten legacy facets. This is verification progress, not proof of completed
retirement or architectural acceptance. The unchanged bundle gate reports
4,293,823 raw JavaScript bytes and 1,108,411 gzip bytes, 461 bytes above the gzip
ceiling; other bundle limits pass. The measurement is recorded in
workbook-deferred-performance.md and .tmp/bundle775.log. No optimization or budget
change was made. git diff --check passes.

## Increment 776 — legacy table-range selection retired

Migrated three legacy table-selection cases to guarded current interaction tests:
committing draft 42 before selecting the renderer-provided range, adding that
range to the selection, and preserving an active formula-reference draft. The
commit case additionally verifies exact document and selection undo/redo. Removed
selectTableRange from the old selection API and implementation. One legacy
clipboard fixture now sets up its disjoint source through addRange directly;
its payload assertions are unchanged. Original source/hashes and mapping are in
workbook-table-selection-retirement.json. No current production behavior changed.

Validation passes: three focused cases, all 1,751 session tests / 286 files,
96 interaction tests / 15 files, four legacy clipboard interoperability cases,
session/interaction/app builds, root boundary/parity checks (871/871 reviewed),
and git diff --check. Evidence: .tmp/table776-focused.log,
.tmp/table776-session.log, .tmp/table776-interaction.log,
.tmp/table776-clipboard.log, .tmp/table776-build.log and .tmp/table776-check.log.
Broad checkpoint 775 remains the latest; remaining source retirement and final
acceptance remain open. Performance optimization remains deferred.

## Increment 777 — old context-menu selection helpers retired

Migrated two legacy header/body context-selection cases to guarded current-session
coverage. Current preparation derives target membership itself and commits valid
drafts before opening, whereas legacy helpers accepted an external selected flag
and refused all active edits. New cases retain original column-C/D3 geometry,
selected-target retention and draft text, then verify exact document undo/redo.
Existing current menu tests cover multi-area selection, stale/rejected commits and
newer navigation. The intentional policy difference is recorded with removed source
and hashes in workbook-context-selection-retirement.json.

Removed all three old prepare*ContextMenuSelection methods and the two whole-axis
membership helpers made unused by this cleanup. The first build identified those
unused helpers; they were removed before final verification. No current production
behavior changed.

Validation passes: six focused menu cases, all 1,751 session tests / 286 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/menu777-focused.log,
.tmp/menu777-session-final.log, .tmp/menu777-build-final.log and
.tmp/menu777-check.log. Broad checkpoint 775 remains the latest; remaining source
retirement and final acceptance remain open. Performance remains deferred.

## Increment 778 — old header selection APIs retired

Migrated the three legacy header cases into guarded current-session coverage for
full sheet, whole row/column, additive ranges and header extension. Current
selectHeader derives dimensions from workbook state and preserves earlier disjoint
ranges when extending the latest one; the old helper dropped those earlier ranges.
Tests explicitly record this difference and preserve captured selection snapshots,
workbook identity and history. Original source/hashes and mapping are retained in
workbook-header-selection-retirement.json.

Removed five legacy header methods, their preparation helper and unused selection
context callbacks for editor commit/formula mode. No current production behavior
changed. Validation passes: three focused cases, all 1,751 session tests / 287 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/header778-focused.log,
.tmp/header778-session.log, .tmp/header778-build.log and .tmp/header778-check.log.
Broad checkpoint 775 remains the latest; remaining retirement and final acceptance
remain open. Performance optimization remains deferred.

## Increment 779 — legacy Tab/table navigation retired

Migrated the original Product/Qty/Price/Amount Tab fixture and ordinary forward/
backward Tab into guarded current-session tests. Coverage includes wrapping,
row insertion before totals, calculated-column propagation, retained Total label,
numeric total 31 and exact document/selection undo-redo. Current totals explicitly
qualify SalesData[Amount]; the old implementation used implicit [Amount]. This
representation difference and original source/hashes are retained in
workbook-table-tab-retirement.json.

Removed legacy selection Tab, table Tab coordination, table-navigation helpers,
its private context type/internal API and hidden-axis helper. The latter was
identified as unused by the first build and removed before final verification.
No current production behavior changed.

Validation passes: two focused cases, all 1,751 session tests / 288 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/tab779-focused-final.log,
.tmp/tab779-session-final.log, .tmp/tab779-build-final.log and
.tmp/tab779-check.log. Broad checkpoint 775 remains the latest; remaining source
retirement and final acceptance are open. Performance optimization stays deferred.

## Increment 780 — unused legacy navigation internals removed

Following navigation/Tab retirement, removed getNavigatedCoord, moveActiveCellBy,
the directional hidden-axis helper, their internal forwarding and the obsolete
Direction type/export. Also removed the unused isActiveCell predicate. getFocusCell
is now private; its internal focus reader remains required by session composition.
Original source/hashes and current coverage references are preserved in
workbook-legacy-navigation-removal.json. No current production behavior changed.

Validation passes: all 1,751 session tests / 288 files, session/app builds, root
boundary/parity checks (871/871 reviewed), source caller search and git diff --check.
Evidence: .tmp/nav780-session.log, .tmp/nav780-build.log and
.tmp/nav780-check.log. Broad checkpoint 775 remains the latest; source retirement
and final architectural acceptance remain open. Performance remains deferred.

## Increment 781 — legacy range extension retired

Migrated four legacy cases into three guarded current-session tests: duplicate
disjoint-range extension cases share one regression, and row/column cases preserve
their original intersecting merge fixtures. The current header policy includes
complete intersecting merged cells (already specified by workbook-cell-selection
coverage), whereas the old whole-axis helper retained narrower bands. This
contract difference is explicit in workbook-selection-extension-retirement.json
along with removed source/hashes. Captured selections remain immutable and
selection-only operations preserve workbook/history. Removed the legacy extend
API/implementation after its final callers migrated. No product behavior changed.

Validation passes: three focused cases, all 1,750 session tests / 289 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Evidence: .tmp/extend781-focused.log,
.tmp/extend781-session.log, .tmp/extend781-build.log and .tmp/extend781-check.log.
Broad checkpoint 775 remains the latest; source retirement and final acceptance
remain open. Performance optimization stays deferred.

## Increment 782 — remaining legacy selection reads retired

Migrated the last getBounds/isCellSelected consumer to guarded current coverage:
activating covered B1 selects merged A1:B2, merge read models disable re-merge and
enable unmerge, and the outer-border descriptor updates the border read model.
Captured models remain stable and exact document undo/redo is verified. Removed
the two legacy read methods and their containment helpers/imports. Original source
and hashes are in workbook-selection-read-retirement.json. No current production
behavior changed.

Validation passes: focused regression, all 1,750 session tests / 290 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. The first build caught an unused RectBounds type import, which
was removed before successful final builds. Evidence: .tmp/read782-focused.log,
.tmp/read782-session.log, .tmp/read782-build-final.log and .tmp/read782-check.log.
Broad checkpoint 775 remains the latest; source retirement and final acceptance
remain open. Performance remains deferred.

## Increment 783 — direct legacy merge API retired

Migrated four merge cases to guarded current descriptor coverage for all,
horizontal and vertical merges, anchor content, retained selection and exact
undo/redo, plus unavailable merge/unmerge commands for disjoint ranges. Current
covered-content discard requires the explicit confirmation descriptor; ordinary
merge is first verified to reject without changing the workbook. Original cases
and mapping are in workbook-merge-command-retirement.json.

Direct legacy mergeSelection/splitSelection APIs are now private because their
legacy descriptor dispatcher still calls them. The border equivalence fixture
sets up its old merge directly through the engine; border assertions are unchanged.
No current production behavior changed.

Validation passes: four focused cases, all 1,750 session tests / 291 files,
session/app builds, root boundary/parity checks (871/871 reviewed), and
git diff --check. Final builds follow removal of an unused test import caught by
the initial build. Evidence: .tmp/merge783-focused.log,
.tmp/merge783-session.log, .tmp/merge783-build-final.log and .tmp/merge783-check.log.
Broad checkpoint 775 remains the latest; remaining retirement and final acceptance
remain open. Performance optimization stays deferred.

## Increment 784 — merge clipboard publication and legacy helpers

Current merge and split commands left the submitted copy outline visible. Capture
the clipboard epoch with each merge/unmerge or discard-confirmation submission
and dismiss that matching outline in the successful commit publication. Clipboard
data remains available. Rejection retains the outline, and newer copies made
while the command is pending or by a commit subscriber survive. Six guarded
current-session regressions cover these cases, descriptor availability, invalid
merge modes and editing availability. The original failing reproduction is in
.tmp/merge784-focused.log; final focused coverage passes.

Retired the old toolbar merge descriptor test and made four legacy merge helpers
private; the generic legacy toolbar dispatcher still needs their implementations.
Original source/hashes and contract differences are retained in
workbook-merge-clipboard-retirement.json. Current copy rejects merged selections,
so split/race tests explicitly copy an ordinary cell before selecting the merge.
The first expanded test run exposed that fixture assumption; no clipboard policy
was changed to make it pass.

Validation passes: all 1,755 session tests / 292 files, six focused regressions,
68 grid DOM tests / four files, session/app builds, root architecture/parity checks
(871/871 reviewed) and git diff --check. Evidence: .tmp/merge784-session.log,
.tmp/merge784-focused-final.log, .tmp/merge784-grid.log,
.tmp/merge784-app-build.log and .tmp/merge784-check.log. The bundle check exits 1:
1,108,443 gzip bytes exceeds the unchanged budget by 493 bytes. This remains a
documented deferred performance gap; no optimization or budget change was made.
Broad checkpoint 775 remains the latest complete workspace/browser run. Remaining
legacy facets and final acceptance remain open.

## Increment 785 — sheet-view commands and clipboard publication

Current freeze-pane and worksheet-gridline commands also retained an obsolete
copy outline after successful commits. Added both command kinds to the existing
sheet command clipboard-epoch handling. Matching outlines disappear before the
committed snapshot is published; clipboard data survives, rejected input keeps
its outline, and newer copies submitted while pending or by commit subscribers
remain visible. The original two failing cases are in .tmp/view785-repro.log.

Four new guarded regressions verify these rules, serializable commands, exact
one-step document undo/redo, active-cell freezing at C4, unfreeze and independence
from print-gridline settings. The existing three current sheet-view cases are now
legacy-import guarded too; they cover captured destination sheets, all presets,
immutable snapshots, editing availability and split preparation. Migrated three
legacy cases and made ten old sheet-view helpers private. The remaining legacy
toolbar-model fixture sets up panes through its engine; assertions are unchanged.
Source/hashes and contract mapping are in workbook-sheet-view-retirement.json.

All 1,756 session tests / 293 files, seven focused cases and 63 app sheet-view,
workspace-layout and shell DOM tests / four files pass. Evidence:
.tmp/view785-focused.log, .tmp/view785-session.log and .tmp/view785-dom.log.
Root architecture/parity checks pass (871/871 reviewed); see .tmp/view785-check.log.
Session/app builds and git diff --check also pass (.tmp/view785-build.log).
Bundle measurement is 4,293,990 raw / 1,108,454 gzip JavaScript bytes, 504 bytes
above the unchanged gzip budget; the size check exits 1 (.tmp/bundle785.log).
This gap is documented for deferred performance review. Broad checkpoint 775
remains the latest full workspace/browser run. Remaining legacy retirement and
final acceptance are still open.

## Increment 786 — settings commands and shared clipboard dismissal

Reproduced settings commits leaving the submitted copy outline visible
(.tmp/settings786-repro.log). Consolidated the matching sheet/merge submission
fields into clipboardDismissalEpoch and included workbook.setSettings. Successful
commits dismiss that epoch before publication; rejected input and no-op settings
preserve the outline, and copies made while pending or by commit subscribers
survive. Existing stored numeric values are not reinterpreted when separators
change. Current settings commands retain exact one-step undo/redo.

Three guarded current-session cases replace the legacy settings dispatch case and
the settings portion of a combined facet test; that test still checks formatting
and unknown commands. Three other legacy fixtures initialize settings directly on
their engine without changing assertions. Made getSettings,
executeSettingsCommand and dispatchSettingsCommand private, retaining them for the
remaining generic legacy toolbar dispatcher. Original source/hashes and contract
differences are in workbook-settings-retirement.json. Empty current settings are
unchanged rather than a failed legacy descriptor; displayLanguage is rejected
below the app. The existing app dialog tests cover browser-only language changes,
rejected drafts and exact settings undo.

Validation passes: all 1,758 session tests / 294 files, 13 focused settings/merge/
sheet-view cases, the final settings regression (including the original unsupported
Spanish language input), three settings-dialog DOM cases, session/app builds,
root architecture/parity checks (871/871 reviewed), and git diff --check. Evidence:
.tmp/settings786-focused.log, .tmp/settings786-focused-final.log,
.tmp/settings786-session.log, .tmp/settings786-dom.log,
.tmp/settings786-build.log and .tmp/settings786-check.log.
The bundle check exits 1 at 1,108,445 gzip bytes, 495 above its unchanged ceiling;
see .tmp/bundle786.log and the deferred performance review. No performance tuning
was attempted. Broad checkpoint 775 remains the latest full workspace/browser
run; remaining legacy retirement and final acceptance remain open.

## Increment 787 — clear validation and spill test retirement

Migrated the complete seven-case legacy spill-clear file and two toolbar clear
cases to nine guarded current-session cases. The original SEQUENCE(2,1) fixture
retains bold on A1 and italic on A2, seeded before creating the spill. Content,
formatting and all clears reject isolated spill children without document/history
changes, including the unformatted no-op candidate. Anchor-content and complete-
footprint clears publish one document change, preserve/remove the intended formats
and spill state, and support exact document undo/redo.

The original North list-validation scenario now verifies rejected content clear,
retained copy outline, error feedback, clear-all rule removal and exact history,
and warning-mode clearing at B1. Toolbar descriptors verify all three modes,
content-only preservation of bold, outline dismissal, invalid mode rejection and
editing unavailability. Source/hashes are in workbook-clear-retirement.json.
Removed the obsolete spill-clear-session.test.ts file and made the two legacy
clear dispatcher helpers private. Direct legacy clear APIs still serve integration
and seeded metamorphic cases; they are not retired yet. No current production
behavior changed.

Validation passes: nine focused cases, all 1,758 session tests / 294 files,
session/app builds, root architecture/parity checks (871/871 reviewed) and
git diff --check. Evidence: .tmp/clear787-focused-final.log,
.tmp/clear787-session.log, .tmp/clear787-build.log and .tmp/clear787-check.log.
Broad checkpoint 775 remains the latest complete workspace/browser run.
Performance remains deferred; no new timing measurements or optimizations were
made. Final legacy retirement and acceptance remain open.

## Increment 788 — complete clear bundles and authored-format ownership

Migrated four direct legacy clear integration cases to guarded current-session
coverage: the original two-cell 10/20 selection and content/formatting/all clears
of rich annotated bundles. Checks include notes, comment threads, hyperlinks,
every authored format field, borders, conditional formats, validation, merge
preservation, one document publication/revision/history entry and exact document
undo/redo. The current formatting fixture creates the original A1:B1 merge.

The first comparison exposed two existing contract differences, not new product
regressions. Current Clear Content retains annotations (already asserted by
runtime clear-content.test.ts); legacy cleared them. The replacement asserts exact
note/thread/hyperlink retention while Clear All removes the complete cell. Current
authored-cell-format.ts excludes derived dataBar/iconSet fields. The original
full-format payload is explicitly rejected without document/history change, every
supported field is applied, and actual data-bar/icon-set conditional-format rules
(with required thresholds) are created and cleared along with the value rule.
This does not claim the old fixed ratio/icon result is an authored current format.
The initial rule fixture omitted required icon thresholds; it was corrected before
final validation. Evidence: .tmp/clear788-focused.log,
.tmp/clear788-diagnostic.log and .tmp/clear788-focused-final.log.

Original source/hashes and differences are in workbook-clear-bundle-retirement.json.
Removed the four old cases and made clearSelectedFormatting private; generic
legacy toolbar dispatch still uses it. Direct content/all clear calls remain in
calculated-table and seeded metamorphic coverage. No current production behavior
changed. Full session validation passes 1,758 tests / 295 files, with four focused
cases passing. Root architecture/parity checks pass (871/871 reviewed). Evidence:
.tmp/clear788-session.log and .tmp/clear788-check.log.
Final session/app builds pass after removing the unused CellFormat import caught
by the first build (.tmp/clear788-build.log and .tmp/clear788-build-final.log).
Git diff --check passes. Broad checkpoint 775 remains the latest complete
workspace/browser run; remaining legacy retirement and final acceptance are open.
Performance optimization remains deferred, with no new timing measurements.

## Increment 789 — final direct legacy clear APIs retired

Migrated the original four seeded hidden/filtered clear cases without changing
seeds or boolean mode generation. Current coverage checks all four selected rows
are cleared, including manually hidden and filtered rows, while manual visibility
remains and filter results recalculate. Content clear preserves original green
format and border; clear-all removes them. Exact document and selection undo/redo,
one history entry and retained header are verified.

The original calculated-column Tea/Coffee fixture now checks formula inference,
values 10/21, exact undo/redo, the cleared row override, insertion below the first
body row, moved override and the new 4*6 result. Added the original North/South
PivotTable clear rejection, preserving the copied F1 source, selection, document
and history. Its current rejection code is pivotResultCell, replacing the old
protectedPivotTableRegion. Only that clear block is removed from the mixed legacy
pivot test; its other rejection assertions remain. The initial focused run caught
the old code expectation; .tmp/clear789-focused-final.log passes all six cases.

Original source/hashes and explicit mappings are in
workbook-filtered-clear-retirement.json. All direct legacy clear API callers are
now gone; clearSelection and clearSelectedAll become private, joining the already
private clear-formatting/dispatcher helpers. The generic legacy toolbar dispatcher
still uses their implementations. No current production behavior changed.

Validation passes: six focused cases, all 1,759 session tests / 296 files,
session/app builds, root architecture/parity checks (871/871 reviewed) and
git diff --check. Evidence: .tmp/clear789-focused-final.log,
.tmp/clear789-session.log, .tmp/clear789-build.log and .tmp/clear789-check.log.
Broad checkpoint 775 remains the latest complete workspace/browser run.
Remaining legacy retirement and final acceptance are still open; performance
optimization remains deferred.

## Increment 790 — obsolete generic toolbar dispatcher removed

Repository call-site inspection found no callers of legacy toolbar.execute and
only an unknown-command assertion for toolbar.dispatch. Removed both generic
methods, their public union/result types and exports, and replaced that assertion
with a guarded current-session rejection/snapshot-stability check.

This releases the recently privatized clear, merge, freeze, gridline and settings
implementations: removed their command validators, clear feedback conversion,
format-clear helpers, merge selection coordination, redundant settings validation,
and dead context forwarding. Narrowed ToolbarSessionContext to the kernel fields
it actually uses and removed the now-unused SpreadsheetSession range-mutation
history wrapper. Existing specialized legacy formatting, clipboard, filter and
table APIs remain where still called. Current runtime behavior is unchanged.

Captured 735 removed source lines with hashes in
workbook-legacy-toolbar-dispatch-removal.json. Current guarded regressions from
increments 783–789 cover the removed behavior; the focused unknown-command check
passes in .tmp/toolbar790-focused.log. The first structural edit left separators
from removed object properties; those were fixed before runtime testing. The next
compile identified unused imports and the orphan history wrapper, which were
removed before final validation. Initial diagnostics are in
.tmp/toolbar790-build.log and .tmp/toolbar790-build2.log.

Final validation passes: all 1,760 session tests / 296 files, session/app builds,
root architecture/parity checks (871/871 reviewed) and git diff --check. Evidence:
.tmp/toolbar790-session.log, .tmp/toolbar790-build-final.log and
.tmp/toolbar790-check.log. Removed symbols have no remaining source callers.
Bundle measurement remains 4,293,961 raw / 1,108,445 gzip JavaScript bytes; the
unchanged gzip limit is exceeded by 495 bytes (.tmp/bundle790.log, exit 1).
This remains deferred performance work. Broad checkpoint 775 is still the latest
complete workspace/browser run; final retirement and acceptance remain open.

## Increment 791 — renewed full-workspace and compiled-browser checkpoint

Ran npm test with Node 24.13.1: all configured builds, root checks and 11,587 tests /
1,644 files / 37 workspaces pass, including 971 app tests. Then ran the twelve
compiled runtime-release browser groups sequentially with Bun.WebView against
that finished build: all 193 tests / 3,005 assertions pass, no retries. Evidence:
.tmp/full-workspace-791.log, .tmp/release791-browser.log and
workbook-acceptance-791.json. A 3,523-file source/config/test digest matches before
and after verification; no product source was edited in this checkpoint.

The source inventory still contains 29 non-test session files importing the old
workbook and ten legacy facets. These checks renew acceptance evidence for the
current state; they do not close source retirement, schema/adapter comparison or
final architecture review. Bundle check exits 1 at 1,108,445 gzip bytes, 495 above
the unchanged limit; all other size limits pass (.tmp/bundle791.log). Performance
optimization remains deferred and the gap is retained for later review.

## Increment 792 — toolbar forwarding and custom colors

Removed unused toolbar table/filter execute/dispatch forwarders, their API/context
declarations and composition wiring after repository call-site inspection found
no callers. Specialized table/filter facet commands still serve remaining legacy
tests. Migrated the custom-color descriptor case to three guarded current tests,
removed its old execute/dispatch implementations and validator, and initialized
the remaining formatting fixture through the old engine directly. The shared
SpreadsheetCustomColorCommand type remains because app conditional-format
contracts still use it. Source/hashes are in workbook-toolbar-forwarding-retirement.json.

The original custom-color scenario reproduced another stale copy outline:
workbook.rememberColor did not dismiss the submitted copy after a successful
palette commit (.tmp/colors792-repro.log). It now uses the shared clipboard epoch
commit handling. Regressions check normalized #ABCDEF, exact document history,
pre-publication outline dismissal with preserved data, rejected numeric color,
unchanged palette entries and copies created while pending or by commit callbacks.
All three focused cases pass (.tmp/colors792-focused.log). Unlike the legacy
always-handled setter, an unchanged current palette preserves its copy outline.

Validation passes: all 1,762 session tests / 297 files, eight color/conditional-
format UI tests / three files, session/app builds, root architecture/parity checks
(871/871 reviewed) and git diff --check. Evidence: .tmp/colors792-session.log,
.tmp/colors792-dom.log, .tmp/colors792-build.log and .tmp/colors792-check.log.
Bundle check exits 1 at 1,108,447 gzip bytes, 497 above the unchanged ceiling;
recorded in .tmp/bundle792.log and the deferred performance review. Broad checkpoint
791 remains the latest complete workspace/browser run. Remaining legacy retirement
and final architecture/adapter review remain open.

## Increment 793 — obsolete toolbar state derivation removed

Migrated the combined toolbar-state fixture to guarded current snapshots with its
original French settings, C4 freeze boundary, Name/Amount table and North/42 data.
The current sheet-view/table read models verify active table and editing
availability, while captured models and workbook/history remain unchanged when
editing begins. The focused case passes (.tmp/toolbar793-focused.log).

Call-site review then showed getActionsModel is used only for legacy table/filter
fields. Removed its obsolete clear, freeze, gridline, merge, settings and editing
fields, seven private derivation helpers, twenty unused types and public exports.
getSettings remains for the still-used formatting model. The current clear/merge/
sheet-view regressions from earlier increments cover the retired derivations.
Captured 382 source lines and hashes are in workbook-toolbar-state-retirement.json;
this count includes the old model implementation replaced by a smaller table/filter
model. No current runtime behavior changed. Remaining table/filter model callers
are retained for subsequent migration.

Validation passes: all 1,762 session tests / 298 files, session/app builds,
root architecture/parity checks (871/871 reviewed) and git diff --check. Evidence:
.tmp/toolbar793-session.log, .tmp/toolbar793-build.log and
.tmp/toolbar793-check.log. Removed types have no remaining repository source
references. Broad checkpoint 791 remains the latest complete workspace/browser
run. Remaining source retirement and final architecture/adapter review remain
open; performance optimization remains deferred.

## Increment 794 — filter toolbar state and clipboard publication

Migrated the original Name/Amount, North/42 filter toolbar fixture to guarded
current descriptors. It creates and removes the range filter with exact document
undo/redo, one history entry, active/available state transitions and editing
availability. Added pending-copy and commit-subscriber checks, plus protected-sheet
rejection preserving document and clipboard. The first focused run reproduced a
stale copy outline (.tmp/filter794-repro.log).

Range-filter set/remove and nonempty batches consisting entirely of range-filter
removals now capture the shared clipboard epoch. The toolbar clear descriptor is
such a batch. Successful commit publication dismisses the submitted outline while
keeping copied data and newer copies; rejected commands retain their outline.
Centralized the existing command classification in dismissesSubmittedClipboard;
other command kinds retain their prior handling. All four focused cases pass
(.tmp/filter794-focused.log).

Removed the legacy filter toolbar read model, its four types/public exports and
its capability callbacks from the toolbar context/composition. The legacy
getActionsModel now contains only its still-used table field. Original source and
hashes are in workbook-filter-toolbar-retirement.json. The standalone legacy
filter facet and its other callers remain for subsequent retirement.

Validation passes: all 1,765 session tests / 299 files, eight formatting-toolbar
DOM tests, session/app builds, root architecture/parity checks (871/871 reviewed)
and git diff --check. Evidence: .tmp/filter794-session.log,
.tmp/filter794-dom.log, .tmp/filter794-build.log and .tmp/filter794-check.log.
Bundle check exits 1 at 1,108,524 gzip bytes, 574 above the unchanged ceiling;
recorded in .tmp/bundle794.log and the deferred performance review. Broad checkpoint
791 remains the latest full workspace/browser run. Remaining legacy retirement
and final architecture/adapter review remain open.

## Increment 795 — final legacy toolbar actions model removed

Migrated the original table-style fixture to five guarded current-session cases.
All seven initial options and enabled/checked values are verified, followed by
banded-column, totals-row and header visibility commands and conversion to a range.
Each operation checks one history entry and exact document undo/redo. Invalid style
input preserves the workbook/copy outline, and newer copies made while commands
are pending or from a commit callback remain visible.

The original case reproduced stale outlines for table commands
(.tmp/table795-repro.log). table.setStyle, table.setTotalsVisible and table.delete
now use the shared commit-time clipboard epoch handling. The submitted outline is
dismissed with the successful publication while clipboard data survives. All five
focused cases pass (.tmp/table795-focused.log).

Removed the now-unused getActionsModel, its table style derivation and active-table
context callback, and five obsolete types/public exports. Captured 266 removed
source lines and hashes are in workbook-table-style-retirement.json. Specialized
legacy table commands and the toolbar formatting model remain; the generic legacy
toolbar actions model is fully gone. Current table read models stay separate from
sheet-view and filter read models.

Validation passes: all 1,769 session tests / 300 files, seven table-control DOM
cases, session/app builds, root architecture/parity checks (871/871 reviewed) and
git diff --check. Evidence: .tmp/table795-session.log, .tmp/table795-dom.log,
.tmp/table795-build.log and .tmp/table795-check.log. The removed actions model has
no remaining repository source references. Bundle check exits 1 at 1,108,549 gzip
bytes, 599 above the unchanged ceiling (.tmp/bundle795.log); performance remains
deferred. Broad checkpoint 791 remains the latest complete workspace/browser run.
Remaining legacy source retirement and final architecture/adapter review are open.

## Increment 796 — text styles and formatting clipboard publication

Migrated the original descriptor and six-toggle text-style cases to guarded
current-session coverage. Bold, italic, underline and strikethrough toggle on;
bold and strikethrough then toggle off. Every operation checks read-model state,
one history entry, exact document undo/redo and copy-outline dismissal. Invalid
outline style rejects without workbook changes; captured models stay immutable.

Both relative and explicit formatting initially retained the old outline
(.tmp/text796-repro.log). Their session submissions now capture the shared clipboard
dismissal epoch. Successful commits dismiss only the submitted outline while
preserving copied data, newer pending copies and commit-subscriber copies.
Unchanged formatting preserves the copy. All five focused cases pass
(.tmp/text796-focused.log), including explicit formatting, rejected input and races.
Removed two legacy cases and made toggleFormat private because its old formatting
dispatcher still uses it. Source/hashes are in workbook-text-style-retirement.json.

Validation passes: all 1,772 session tests / 301 files, eleven formatting/font-
control DOM tests / two files, session/app builds, root architecture/parity checks
(871/871 reviewed) and git diff --check. Evidence: .tmp/text796-session.log,
.tmp/text796-dom.log, .tmp/text796-build.log and .tmp/text796-check.log.
The slower broad test/build processes were awaited to confirmed exit 0; no restart
or retry was used. Bundle check exits 1 at 1,108,542 gzip bytes, 592 above the
unchanged ceiling (.tmp/bundle796.log), recorded for deferred performance review.
Broad checkpoint 791 remains the latest complete workspace/browser run. Remaining
source retirement and final architecture/adapter review are open.

## Increment 797 — border descriptors and clipboard publication

Migrated the original A1:B2 outer-border descriptor case to guarded current-session
coverage with #123456, width 2 and dashed lines. Tests inspect the actual eight
edges, captured read-model stability, one history entry and exact document undo/redo.
Invalid wavy/NaN preferences reject without changing state; diagonal presets reject.
Preferences remain outside document history and preserve the existing copy outline.

The initial test reproduced a stale outline after applying borders
(.tmp/border797-repro.log). Border submissions now capture the shared clipboard
version so a successful commit dismisses its submitted outline atomically while
preserving copied data, newer pending copies and commit-subscriber copies.
Unchanged commands preserve the outline. All three focused cases pass
(.tmp/border797-focused.log).

Removed the old border descriptor dispatcher, validator and command type after
migrating their sole test caller. Direct legacy preset methods remain for their
unmigrated callers. Removed source and hashes are recorded in
workbook-border-command-retirement.json. Remaining source retirement and final
architecture/adapter review are open.

Validation passes: 1,774 session tests / 302 files, twelve border UI tests / two
files, session/app builds, root architecture/parity checks and git diff --check.
Evidence: .tmp/border797-session.log, .tmp/border797-dom.log,
.tmp/border797-build.log and .tmp/border797-check.log. Bundle check exits 1 at
4,294,451 raw JavaScript / 1,108,549 gzip bytes, 599 over the unchanged gzip ceiling;
all other budget limits pass (.tmp/bundle797.log). This remains documented for
later performance review. Checkpoint 791 remains the latest full-workspace and
compiled-browser verification; this increment does not claim a new broad release pass.

## Increment 798 — alignment and wrapping descriptor retirement

Moved the original nine alignment/wrapping descriptor-state assertions and the
center/bottom/wrap sequence to guarded current-session coverage. The case also
checks one history entry per operation, exact document undo/redo, atomic copy-
outline dismissal, copied-data preservation, immutable captured read models and
invalid balance rejection without document/history changes. The focused case
passes (.tmp/alignment798-focused.log); no current production change was needed.

Removed the unused legacy alignment/wrapping model fields, constructors, command
variants, dispatch branches, validators and five exported types after confirming
there were no remaining consumers. Source and hashes are recorded in
workbook-alignment-retirement.json. Other formatting-model/command callers still
remain; source retirement and the final architecture/adapter review stay open.

Validation passes: all 1,774 session tests / 303 files, session/app builds, root
architecture/parity checks and git diff --check. Evidence:
.tmp/alignment798-session.log, .tmp/alignment798-build.log and
.tmp/alignment798-check.log. No current runtime or app source changed, and no new
performance result is claimed; increment 797 remains the latest bundle measurement.
Checkpoint 791 remains the latest complete workspace/browser verification.

## Increment 799 — final legacy formatting read model and dispatcher

Migrated four original cases to three guarded current-session tests, retaining the
French settings, 42 input, remembered custom color, font/color/wrapping fields,
dashed outer border, text-style descriptors, currency/percent/decimal sequence,
font-size clearing and invalid payload checks. Every tested formatting command
also checks atomic outline dismissal, copied-data retention, one history entry and
exact document undo/redo. Captured read-model state remains stable. Clearing a
format field uses the current authored-format API's explicit null rather than the
legacy undefined convention. All three focused cases pass
(.tmp/format799-focused.log); no current production behavior changed.

With their final consumers migrated, removed the whole legacy formatting read
model, settings/active-cell helpers, descriptor constructors, formatting dispatcher,
validator, private text-style toggle and nine exported types. Direct formatting,
border and history/clipboard helpers remain for unmigrated callers. Removed source
and hashes are recorded in workbook-formatting-model-retirement.json. Remaining
source retirement and final architecture/adapter review are open.

Validation passes: all 1,773 session tests / 304 files, session/app builds, root
architecture/parity checks and git diff --check. Evidence:
.tmp/format799-session.log, .tmp/format799-build.log and .tmp/format799-check.log.
The test count decreased by one because four old cases were consolidated into
three current cases with their original assertions preserved. Current runtime/app
source is unchanged; increment 797 remains the latest bundle measurement and
checkpoint 791 remains the latest complete workspace/browser verification.

## Increment 800 — direct legacy formatting helper retirement

Migrated the original hello-cell wrap, font-family and font-size cases to guarded
current-session tests. The two font cases clear their field using explicit null.
All three retain their original formatting assertions and additionally verify
unchanged input/value, atomic copy-outline dismissal, retained copied data, one
history entry per command and exact document undo/redo. Focused coverage passes
(.tmp/direct800-focused.log).

Replaced five remaining legacy formatting calls used only to prepare clipboard
fixtures with engine.formatCells over the same selection. Paste commands and
assertions remain unchanged; fixture formatting no longer adds unrelated history.
Removed the now-unused public formatSelectedCells helper and its implementation.
Removed source/hashes and fixture substitutions are recorded in
workbook-direct-formatting-retirement.json. No current production source changed.
Legacy border/history/clipboard helpers, other source retirement and final
architecture/adapter review remain open.

Validation passes: all 1,773 session tests / 305 files (including the updated
clipboard fixtures), session/app builds, root architecture/parity checks and
git diff --check. Evidence: .tmp/direct800-session.log, .tmp/direct800-build.log
and .tmp/direct800-check.log. Increment 797 remains the latest bundle measurement;
checkpoint 791 remains the latest complete workspace/browser verification.

## Increment 801 — full workspace and compiled-browser checkpoint

The complete npm test command exits 0: all configured builds, root checks and
11,600 tests / 1,653 files / 37 workspaces pass, including 971 app tests / 145 files.
After it finished, all twelve compiled-browser groups ran sequentially against the
finished build: 193 tests and 3,005 assertions pass, with zero failures or retries.
The source/config/test digest across 3,532 files is unchanged during verification.
Evidence is recorded in workbook-acceptance-801.json, .tmp/full-workspace-801.log
and .tmp/release801-browser.log. No product source changed in this checkpoint.

Bundle check exits 1 at 4,294,451 raw JavaScript / 1,108,549 gzip bytes, 599 above
the unchanged gzip ceiling; other limits pass (.tmp/bundle801.log). This remains
a deferred performance gap. The inventory still contains ten legacy session
facets and 29 non-test session files importing the old workbook. Recent API
retirement is verified, but remaining source cleanup and final architecture and
adapter acceptance are not complete. git diff --check passes.

## Increment 802 — toolbar clipboard/history dispatcher retirement

Migrated the original A copy, A paste, B pasteText, undo/redo, edit-time copy
rejection and unsupported paste-special case to guarded current-session coverage.
The test adds exact document history, one undo entry per paste, unchanged copy
history and preserved edit/clipboard state after rejection. Its initial outline
expectation differed from the documented current policy (increment 713): copy
paste deliberately retains its capture and outline for repeated use. The current
policy is asserted; no product change was made. The focused test passes
(.tmp/history802-focused-final.log); the initial mismatch is retained in
.tmp/history802-focused.log.

Removed the dispatcher, command validator, paste-result conversion, two exported
types and the toolbar's clipboard/history callback wiring. Fifty remaining undo/
redo forwarding calls in legacy tests now invoke the same session undo/redo methods
directly, keeping their surrounding assertions unchanged. Source/hashes and all
forwarder replacements are in workbook-toolbar-history-retirement.json.
The legacy toolbar now contains border helpers only, with no direct old-workbook
import. Remaining legacy retirement and final architecture/adapter review are open.

The first broad run exposed a filename collision: the new case had replaced the
seven increment-774 clipboard/history regressions. Those tests were restored from
this chat's original creation/append commands, and the original retirement record
was recovered from its recorded source and creation script. The new case and its
retirement record now use workbook-toolbar-history-retirement names. The initial
1,766-test run is superseded; final validation below includes both suites.

Final validation passes: all 1,773 session tests / 306 files, session/app builds,
root architecture/parity checks and git diff --check. Evidence:
.tmp/history802-session-final.log, .tmp/history802-build-final.log and
.tmp/history802-check-final.log. Current production source is unchanged; checkpoint
801 remains the latest full workspace/browser and deferred bundle measurement.

## Increment 803 — border preset integration coverage

Migrated eight original border integration cases to a guarded current-session
suite, retaining every border-side/style assertion for outer/inner presets,
horizontal/vertical interiors, disjoint ranges, pending color/width, dashed
strokes, outer restyling, separate shared-seam ownership and none/undo. Each
preset additionally checks atomic outline dismissal, copied-data retention, one
history entry, exact document undo/redo and preserved border preferences. All
eight focused cases pass (.tmp/borders803-focused.log).

Removed the original cases and the now-unused legacy hasBorderInSelection and
setNextBorderLineStyle APIs/implementations. Preset/color/width helpers remain for
clipboard fixtures and merged-border parity coverage. Source/hashes are retained
in workbook-border-presets-integration-retirement.json. No current runtime/app
source changed. Remaining legacy retirement and final architecture/adapter review
are open.

Validation passes: all 1,773 session tests / 307 files, session/app builds, root
architecture/parity checks and git diff --check. Evidence:
.tmp/borders803-session.log, .tmp/borders803-build.log and .tmp/borders803-check.log.
Checkpoint 801 remains the latest complete workspace/browser verification and
bundle measurement; performance optimization remains deferred.

## Increment 804 — clipboard border integration retirement

Migrated the two remaining clipboard-border integration cases to guarded current-
session coverage. Format-only paste retains Keep/Text, replaces destination italic
and text color with bold/background formatting, and preserves copied border styles.
Copy/paste also retains independent seam contributions: thin default-color right
edge and thick red left edge. Every original assertion remains, with one paste
history entry, retained clipboard data and exact document undo/redo added. Both
focused cases pass (.tmp/bordercopy804-focused.log).

Removed those old cases, the now-unused legacy pending-border color/width setters,
and their setState callback. The legacy preset helper remains for the merged-cell
parity case and one transpose fixture; the facet is not yet retired. Source/hashes
are in workbook-border-clipboard-integration-retirement.json. No current runtime
or app source changed. Remaining source retirement and final architecture/adapter
review are open.

Validation passes: all 1,773 session tests / 308 files, session/app builds, root
architecture/parity checks and git diff --check. Evidence:
.tmp/bordercopy804-session.log, .tmp/bordercopy804-build.log and
.tmp/bordercopy804-check.log. Checkpoint 801 remains the latest full workspace/
compiled-browser verification and bundle measurement; performance remains deferred.

## Increment 805 — legacy toolbar facet removed

Before removing the merged-border legacy comparison, ran it successfully for all
ten presets and captured each edge owner's style in a checked-in fixture
(.tmp/borders805-capture.log). The current-only guarded suite now tests every
preset independently against those captured expectations, retaining the original
A1:B2 merge inside A1:C3 selection. It also checks exact undo/redo and one history
entry; none on empty borders remains unchanged. All twelve focused border tests
pass (.tmp/borders805-focused.log). The fixture excludes allocation order, matching
the original comparison, and its provenance/hash is recorded.

Replaced the last transpose-test border fixture with the identical B1 top-edge
engine patch, leaving its paste, conditional-format and validation assertions
unchanged. Removed the entire toolbar-session facet, composition, API export,
three pending-border state fields and snapshot equality checks. The remaining
custom-color command shape is used only by app conditional-format host adapters
and now lives in the app facade. Source/hashes, fixture replacement and captured
expectation provenance are in workbook-toolbar-facet-retirement.json.

Nine legacy session facets remain. No current spreadsheet runtime behavior
changed; remaining legacy retirement and final architecture/adapter review are open.

Validation passes: all 1,782 session tests / 308 files, eight color/conditional-
format UI tests / three files, session/app builds, root architecture/parity checks
and git diff --check. Evidence: .tmp/toolbar805-session.log,
.tmp/toolbar805-dom.log, .tmp/toolbar805-build.log and .tmp/toolbar805-check.log.
The nine-test increase comes from splitting the ten-preset loop into ten distinct
cases. Checkpoint 801 remains the latest complete workspace/browser verification
and bundle measurement; performance optimization remains deferred.

## Increment 806 — unused legacy selection focus state

Removed the legacy selection facet's write-only focus field, unused internal
getFocus/buildRange entry points, private focus accessor, and unreachable manual-
visibility branch. Its setFocus coordination callback still returns the same
resolved visible coordinate, now directly, for callers that use that result.
Public selection methods and buildState retain their existing resolution/merge
behavior. Effective visibility still comes from the engine's effective-hidden maps.
The unused dismissClipboardOverlay context requirement and callback are removed.

Repository caller searches established that nothing read focus, called the two
removed internal entry points, selected manual mode or invoked the dismissal
callback. Source/hashes and this evidence are recorded in
workbook-selection-dead-state-retirement.json. No current production behavior was
changed and no implementation-mirroring tests were added. Nine legacy facets and
final architecture/adapter review remain open.

Validation passes: all 1,782 session tests / 308 files, session/app builds, root
architecture/parity checks and git diff --check. Evidence:
.tmp/selection806-session.log, .tmp/selection806-build.log and
.tmp/selection806-check.log. Checkpoint 801 remains the latest full workspace/
compiled-browser verification and bundle measurement; performance remains deferred.

## Increment 807 — remove obsolete selection-focus coordination

After increment 806 removed write-only focus state, traced every remaining focus
callback. Only PivotTable semantic selection and SpreadsheetSession reconciliation
consume its resolved coordinate. Those two paths remain, with names that describe
coordinate resolution (resolveSelectionCoord/internal.resolveCoord).

Removed discarded coordinate-resolution calls from clipboard, editor, sheets,
tables, structural operations, pivot creation/copy/move and drill-through, along
with unused context requirements and composition callbacks. The removed calls no
longer mutated any state; selection construction and all return-value consumers
remain intact. No tests or current runtime behavior were removed or changed.
Source/hashes and caller evidence are in workbook-selection-coordination-retirement.json.
Nine legacy facets and final source/architecture/adapter review remain open.

Validation passes: all 1,782 session tests / 308 files, session/app builds, root
architecture/parity checks and git diff --check. Evidence: .tmp/coord807-session.log,
.tmp/coord807-build.log and .tmp/coord807-check.log. Checkpoint 801 remains the latest
complete workspace/browser verification and bundle measurement; performance
optimization remains deferred.

## Increment 808 — redundant legacy edit-mode guards

Inspection of the remaining sheet-switch wrapper confirmed it still serves
unmigrated clipboard fixtures, including asynchronous sheet-change cancellation;
it remains in place. In adjacent table/structural composition, removed two unused
formula-mode callback requirements and five redundant queries. Each query was
combined with an editingCell check on the same synchronous state, while
EditorSessionFacet.isFormulaMode is true only when editingCell is non-null. The
existing active-edit guard therefore preserves the same command restrictions.

The sheet-switch formula-mode distinction remains because it changes behavior.
No tests or current runtime behavior changed. Removed source/hashes and the guard
implication are recorded in workbook-edit-mode-guard-retirement.json. Nine legacy
facets and final source/architecture/adapter review remain open.

Validation passes: all 1,782 session tests / 308 files, session/app builds, root
architecture/parity checks and git diff --check. Evidence:
.tmp/editguards808-session.log, .tmp/editguards808-build.log and
.tmp/editguards808-check.log. Checkpoint 801 remains the latest full workspace/
compiled-browser verification and bundle measurement; performance remains deferred.

## Increment 809 — create-table descriptor and clipboard publication

Migrated the original Name/Amount/North/42 create-table descriptor case to guarded
current-session coverage, preserving table/header and invalid reference/header
checks. The initial case reproduced a stale outline after successful creation
(.tmp/create809-repro.log). Create-table dialog submissions now capture the shared
clipboard epoch, so the commit atomically dismisses the submitted outline while
preserving copied data and newer pending or commit-subscriber copies. Three
focused tests pass (.tmp/create809-focused.log), including exact document/selection
undo/redo and one history entry.

Removed the legacy create-table descriptor dispatcher, validator and type after
migrating their only caller. Direct legacy creation APIs remain for other tests.
Source/hashes are in workbook-create-table-command-retirement.json. Remaining
source retirement and final architecture/adapter review remain open.

Validation passes: all 1,784 session tests / 309 files, thirteen table/create-dialog
UI tests / three files, session/app builds, root architecture/parity checks and
git diff --check. Evidence: .tmp/create809-session.log, .tmp/create809-dom.log,
.tmp/create809-dialog-dom.log, .tmp/create809-build.log and .tmp/create809-check.log.
Bundle check exits 1 at 4,294,477 raw JavaScript / 1,108,547 gzip bytes, 597 above
the unchanged gzip ceiling; other limits pass (.tmp/bundle809.log). This is recorded
for deferred performance review. Checkpoint 801 remains the latest complete
workspace/browser verification.

## Increment 810 — table resize/total dispatcher retirement

Migrated the original SalesData Name/Amount/North/42 resize and sum-total case to
guarded current-session coverage. Resizing initially retained a stale copy outline
(.tmp/structure810-repro.log). Resize and total-function submissions now capture
the clipboard epoch, so successful commits dismiss only their submitted outline.
Tests preserve newer pending/subscriber copies, rejected-command state, one history
entry and exact document undo/redo. Current totals use the qualified formula
=SUBTOTAL(109,SalesData[Amount]); with the full formula pack the result is 42.

Initial fixture fixes selected the actual totals row after undo and enabled the
formula pack for calculated-value assertions. All four focused cases pass
(.tmp/structure810-focused-final.log). Removed the legacy structure dispatcher and
its type after migrating the sole caller. Direct resize/total methods remain for
other callers. Source/hashes are in workbook-table-structure-command-retirement.json.
Remaining source retirement and final architecture/adapter review remain open.

Validation passes: 1,787 session tests / 310 files, seven table UI tests, root
architecture/parity checks and session/app builds. The initial build caught a
union narrowing issue in the rejection test; an explicit resize-kind check fixed
it and all four focused cases passed again. Evidence:
.tmp/structure810-session.log, .tmp/structure810-dom.log,
.tmp/structure810-check.log, .tmp/structure810-focused-typed.log and
.tmp/structure810-build-final.log. git diff --check passes. Bundle check exits 1 at
4,294,530 raw / 1,108,557 gzip bytes, 607 above the unchanged ceiling; other limits
pass (.tmp/bundle810.log). This remains deferred performance work. Checkpoint 801
is still the latest complete workspace/browser verification.

## Increment 811 — table dialog dispatcher retirement

Migrated the original Product/Qty/Price SalesData fixture and rename, duplicate
removal and sorting sequence to guarded current-session coverage. All original
outcomes remain: SalesByProduct name, first Tea row retained, Mint after duplicate
removal, Coffee/Mint/Tea ascending order, and rejection of A1 names or negative
column indexes. Current sort descriptors use value/col rather than columnIndex.

The initial case reproduced stale outline publication on rename
(.tmp/dialog811-repro.log). Rename, table duplicate-removal and sort commands now
capture the shared clipboard epoch, preserving newer pending/subscriber copies.
Four focused cases pass (.tmp/dialog811-focused.log), with one history entry per
operation and exact document undo/redo. Removed the legacy toolbar table dispatcher,
its type and three validators after migrating the sole caller. Direct methods
remain for other callers. Source/hashes are in
workbook-table-dialog-command-retirement.json. Remaining source retirement and
final architecture/adapter review are open.

Validation passes: all 1,790 session tests / 311 files, seven table UI tests,
session/app builds, root architecture/parity checks and git diff --check. Evidence:
.tmp/dialog811-session.log, .tmp/dialog811-dom.log, .tmp/dialog811-build.log and
.tmp/dialog811-check.log. Bundle check exits 1 at 4,294,595 raw / 1,108,570 gzip
bytes, 620 above the unchanged gzip ceiling; other limits pass (.tmp/bundle811.log).
Performance remains deferred. Checkpoint 801 remains the latest full workspace/
compiled-browser verification.

## Increment 812 — direct table rename/removal retirement

Migrated the original Status/Amount, Open/Closed fixture to guarded current-session
coverage. Invalid A1 names leave history unchanged; rename and filtered table
removal each create one history entry with exact document undo/redo. Removal
retains cell contents, clears hidden filter rows, and undo restores the criteria.
The initial rejection was a test command-shape error: current table.delete takes
tableIds, an array. No production correctness fix was needed.

Removed legacy rename/remove after migrating their only caller, and removed
createFromCurrentRegion after verifying it had no callers. Exact removed source
and hashes are retained in workbook-table-rename-remove-integration-retirement.json.
Nine legacy facets and the final architecture/adapter review remain open.

Validation: all 1,790 session tests / 312 files pass, as do root architecture/parity
checks. Logs: .tmp/tableremove812-session.log and .tmp/tableremove812-check.log.
The final focused test additionally checks successful table creation and filtering;
its result is in .tmp/tableremove812-focused-final.log. Session/app builds and git diff --check also pass; build evidence is in
.tmp/tableremove812-build.log. Performance optimization remains deferred; the
latest measured bundle gap is increment 811's 620 gzip bytes over the unchanged
ceiling. Checkpoint 801 remains the latest full workspace/browser verification.

## Increment 813 — table totals and styling retirement

Migrated three integration cases to guarded current-session coverage: the original
Status/Amount Open10/Closed20 totals fixture, Product/Amount Tea10 styles fixture,
and Tea10/Coffee20 hidden-header filter fixture. Totals still evaluate to 30 and
undo/redo restores exact documents through both total-function and totals-row
changes. Current descriptors use stable column IDs and aggregate totals, and the
formula input explicitly qualifies SalesData[Amount]. Style flags and header
normalization retain their original behavior. Hiding a header clears filtering;
undo restores its criteria and hidden rows. Both filter application and a captured
header sort command reject after hiding the header, without changing history.

Removed legacy createSetColumnTotalCommand, executeTotalRowCommand,
dispatchTotalRowCommand, setColumnTotal, setTotalRow and setStyleOptions, plus
unused imports and the session re-export of SpreadsheetTableTotalRowCommand.
The shared core type remains used by the legacy renderer. Remaining legacy
structural tests use equivalent direct engine mutations for fixture setup; their
row/column command and undo assertions remain unchanged. Exact removed sources,
hashes and fixture substitutions are in
workbook-table-totals-style-integration-retirement.json. Nine legacy facets and
final architecture/adapter review remain open.

All three focused cases, 1,790 session tests / 313 files, seven table UI tests and
root architecture/parity checks pass. Evidence: .tmp/totals813-focused-final.log,
.tmp/totals813-session.log, .tmp/totals813-dom.log and .tmp/totals813-check.log.
Session/app builds pass (.tmp/totals813-build.log), as does git diff --check.
No current production behavior or performance tuning changed. The latest measured
bundle gap remains increment 811's 620 gzip bytes over the unchanged ceiling.
Checkpoint 801 remains the latest complete workspace/browser verification.

## Increment 814 — table row/column edits and selected bands

Migrated the three original row, column and hidden-header integration cases to
current-session coverage. Fixtures retain Open10/Closed20 and Tea2/5 Coffee3/7,
totals formulas (now fully qualified) and values, generated Column2 labels,
visible selected bands, and original undo outcomes. Tests additionally assert
exact document/selection undo and redo.

Inspecting the retired selection clipping exposed a current correctness gap:
read-model commands always captured count 1. The focused regression failed
(.tmp/axis814-repro.log). Commands now capture selected row/column bands clipped
to table bounds, excluding headers/totals from body counts. Disjoint selections
disable structural UI commands; deleting all columns is disabled. Existing
header/totals insertion boundaries remain covered. Multi-row and multi-column
insertion/deletion work through actual React controls and restore exact history.

Removed eight legacy public structural table methods, four private context/
selection helpers, two private interfaces and an unused import after migrating
their callers. Source and hashes are in
workbook-table-axis-integration-retirement.json. Nine legacy facets and final
architecture/adapter review remain open.

Validation passes: nine focused session cases, all 1,792 session tests / 314
files, nine table UI tests, session/app builds, root architecture/parity checks
and git diff --check. Evidence: .tmp/axis814-focused-final.log,
.tmp/axis814-session.log, .tmp/axis814-dom-final.log, .tmp/axis814-build.log and
.tmp/axis814-check.log. Bundle measurement is 4,294,905 raw / 1,108,687 gzip
bytes; its unchanged gzip ceiling is exceeded by 737 bytes, while other limits
pass (.tmp/bundle814.log). This is recorded for deferred performance review,
without tuning or changing budgets. Checkpoint 801 remains the latest complete
workspace/browser verification.

## Increment 815 — table cleanup and sorting retirement

Migrated the original Product/Qty Tea2 Coffee3 Tea2 duplicate fixture and
Region/Product/Qty WestTea1 EastPear2 EastBanana5 multi-key sort fixture. Current
coverage preserves removal/unique counts, compacted table and selection, cleared
trailing cells, Banana/Pear/Tea row ordering, primary sort metadata and exact
workbook/selection undo/redo. Current semantic duplicate cleanup intentionally
clears its clipboard capture; this differs from direct workbook commands.

The initial regression exposed stale copy-outline publication through semantic
sort commands (.tmp/sort815-repro.log). Multi-column, single-column and color
sort submissions now capture the shared clipboard epoch. Commit publication
hides only the submitted outline; pending or subscriber-created copies survive.
Unchanged/rejected sorting preserves clipboard and history. Eight focused cases
pass (.tmp/sort815-focused-final.log), and the existing multi-key React sort test
now checks outline dismissal and capture retention through the actual controls.

Removed the two legacy direct methods, their unused selection helper and four
imports after migrating their only callers. Removed sources/hashes and semantic
mapping notes are in workbook-table-cleanup-sort-integration-retirement.json.
Nine legacy facets and final architecture/adapter review remain open.

Validation passes: all 1,798 session tests / 315 files, nine table UI tests and
root architecture/parity checks (.tmp/sort815-session.log,
.tmp/sort815-dom-final.log and .tmp/sort815-check.log). Session/app builds pass
(.tmp/sort815-build.log), as does git diff --check. Bundle measurement is
4,294,978 raw / 1,108,693 gzip bytes: 743 over the unchanged gzip ceiling, with
all other limits passing (.tmp/bundle815.log). Performance optimization stays
deferred; checkpoint 801 remains the latest complete workspace/browser check.

## Increment 816 — resize selection completion

Migrated the original Product/Amount/Region Tea10West resize fixture to the
current semantic resize command. The regression reproduced a stale selection:
the table grew to A1:C2 while selection stayed A1:B2
(.tmp/resize816-repro.log). Successful resizing now uses the common selection
completion path with the navigation epoch captured at submission. The new range
publishes with the table change and is recorded in selection history. Queued or
subscriber navigation survives; rejected resizing does not move selection.

Three new focused cases and four existing resize/totals cases pass
(.tmp/resize816-focused.log). Removed the old resize method after migrating its
sole caller and the unused getActiveTable method. The shared table lookup helper
remains used by the legacy pivot facet. Source/hashes are retained in
workbook-table-resize-integration-retirement.json. Creation methods, nine legacy
facets and final architecture/adapter review remain open.

All 1,800 session tests / 316 files and root architecture/parity checks pass
(.tmp/resize816-session.log, .tmp/resize816-check.log). Session/app builds and all 20 workspace table
UI cases pass (.tmp/resize816-build.log and .tmp/resize816-dom.log), as does
git diff --check. The bundle measures 4,295,222 raw / 1,108,748 gzip bytes,
798 over the unchanged gzip ceiling; other limits pass (.tmp/bundle816.log).
Performance optimization remains deferred; checkpoint 801 remains the latest
complete workspace/browser verification.

## Increment 817 — legacy table facet removed

Migrated the remaining four creation scenarios: named Region/Amount
North10/South20, single-cell Product/Qty Tea3 region discovery with separate D1
content, headerless typed references, and invalid overlapping/disjoint creation.
Current tests preserve labels, columns, table ranges, selection, existing cells,
and exact document/selection history. Case-insensitive name resolution is
verified by SUM(salesdata[Amount]) = 30. An initial attempted goTo(name) assertion
used an API that does not provide the old engine lookup; the formula assertion
verifies the relevant name semantics without adding a navigation feature.

Current creation explicitly receives a single-area reference. The retired
createFromSelection rejected disjoint selections; the current dialog instead
uses an active-cell default and accepts an explicit reference. Existing tests
retain that disjoint-default behavior, and this migration verifies that disjoint
submitted references and overlap reject without history. No production creation
behavior changed.

Removed table-session.ts and all table facet construction, instance properties,
context wiring and public type exports. Its unchanged lookup helper moved
privately to pivot-table-source-lifecycle.ts, its sole remaining caller. One old
paste-history fixture now uses equivalent engine table creation, retaining its
history assertion. Source/hashes and mapping notes are archived in
workbook-table-facet-retirement.json. Eight legacy facets remain: clipboard,
editor, filters, pivotTables, selection, sheetObjects, sheets and structural.
Final architecture/adapter review remains open.

Four focused cases, all 1,800 session tests / 317 files, six creation UI tests
and root architecture/parity checks pass. Evidence is recorded in
.tmp/create817-focused-final.log, .tmp/create817-session.log,
.tmp/create817-dom.log, .tmp/create817-check.log and .tmp/create817-build.log.
Session/app builds and git diff --check also pass.
Performance remains deferred; increment 816 is the latest bundle measurement,
and checkpoint 801 remains the latest complete workspace/browser verification.

## Increment 818 — full workspace and compiled-browser checkpoint

Ran npm test to completion, including all configured builds/root checks and all
37 workspace suites: 11,629 tests / 1,665 files, including 973 app tests / 145
files (.tmp/full-workspace-818.log). Then ran all twelve compiled Bun.WebView
release groups sequentially against the finished build: 193 tests, 3,005
assertions, zero failures/retries (.tmp/release818-browser.log).

No product source changed during this checkpoint. A digest over 3,543 tracked and
untracked source/config/test files matches before and after verification. The
fresh inventory confirms 27 session files importing the old workbook and eight
legacy facets. Final retirement and architecture/adapter review remain open.
The acceptance artifact is workbook-acceptance-818.json.

The bundle check still exits 1 at 4,295,222 raw / 1,108,748 gzip bytes, 798 over
the unchanged gzip ceiling; all other limits pass (.tmp/bundle818.log).
Performance optimization remains deferred. git diff --check passes.

## Increment 819 — unused legacy filter APIs

A caller audit found eleven unused filter facet entry points: generic execute/
dispatch, toolbar execute/dispatch, applyFilterTarget, clearFilterTarget,
reapplyFilterTarget/reapplyRangeFilters, sortFilterRangeByColumn/Color and
isConditionReady. Removed those methods and interface declarations, two unused
command unions, the toolbar validator and unused imports/exports. Removed four
newly orphaned filter-actions functions for range sort forwarding and reapply.
Underlying apply/clear helpers remain used by range commands and were retained.

No tests or current production behavior changed. Used direct filter methods,
header-menu dispatch and criteria utilities remain. Exact source/hashes are in
workbook-filter-unused-api-retirement.json. Eight legacy facets remain; filter
behavior migration and final architecture/adapter review remain open.

Validation passes: all 1,800 session tests / 317 files, session/app builds,
root architecture/parity checks and git diff --check. Evidence:
.tmp/filter819-session.log, .tmp/filter819-build.log and .tmp/filter819-check.log. Checkpoint 818 remains the latest complete workspace/
browser verification. Performance optimization remains deferred, with the latest
798-byte gzip budget gap recorded there; no optimization or budget change made.

## Increment 820 — range-filter integration and region retirement

Migrated the two original range-filter integration scenarios: Status/Open/Closed/
open matches without case sensitivity while retaining the header, and the
Status/Open/Closed/Open current-region sequence creates, applies the selected
value, changes to Closed and clears the criterion. All original criteria,
filtered-row and availability assertions remain. Added exact document/selection
undo and redo across all four commands and one-history-entry checks.

Removed six legacy facet methods (creation and selected-value availability/
commands, setFilterColumnCriterion and clearFilterColumn), their six old
filter-actions functions, and unused selection context fields. The entire
filter-region.ts module became orphaned and was removed. Source/hashes are in
workbook-range-filter-integration-retirement.json. Current production behavior
and remaining old tests are unchanged. The first focused attempt used a helper
not exported by the public runtime barrel; the corrected package-local import
matches its existing tests. Both focused cases pass
(.tmp/filter820-focused-final.log).

All 1,800 session tests / 318 files, session/app builds, root architecture/parity
checks and git diff --check pass. Evidence is retained in
.tmp/filter820-session.log, .tmp/filter820-build.log and .tmp/filter820-check.log. Eight legacy facets and
final architecture/adapter review remain open. Checkpoint 818 remains the latest
full workspace/browser verification. Performance optimization stays deferred.

## Increment 821 — obsolete filter-menu source state

Removed the old session-owned active filter menu source after confirming its only
caller was the migrated integration test. Current open/close state belongs to
WorkbookTableFilterOverlay, with immutable renderer models and session commands
for spreadsheet mutations. New guarded workspace UI coverage opens, toggles,
switches and cancels the menu, restores trigger focus, and verifies zero session
notifications and the identical session snapshot throughout. Legacy getter clone
mutation and notification-count assertions were API mechanics; their replacement
checks current observable behavior at the browser-host layer.

Removed three methods, their interface declarations, the source field/type,
clone/equality helpers, notify context wiring and unused imports/exports. Exact
removed sources/hashes and mapping notes are in
workbook-filter-menu-state-retirement.json. The focused UI case passes
(.tmp/menu821-focused-final.log). Current production behavior did not change.
Eight legacy facets and final architecture/adapter review remain open.

Validation passes: all 1,799 session tests / 318 files, 21 workspace table UI
cases, session/app builds, root checks and git diff --check. Evidence:
.tmp/menu821-session.log,
.tmp/menu821-dom.log, .tmp/menu821-build.log and .tmp/menu821-check.log.
Checkpoint 818 remains the latest full workspace/browser verification.
Performance optimization remains deferred.

## Increment 822 — worksheet filter read-model migration

Migrated the original Status/Amount Open30 Closed10 Open20 fixture to current
range-header, menu and effective-color read models. Retains labels, filtered and
sort flags, text/numeric column types, option counts/criteria and normalized green
background color. Adds selected flags, no-color counts, read-only publication
checks, blank enumeration after expanding the range and captured snapshot
stability. Current models identify the default range filter explicitly; colors
are a separate model, and blank labels remain localized in the app.

Removed getHeaderModel and the orphaned single-region buildFilterHeaderModel
helper after migrating their only caller. Other header/menu methods retain
callers. Exact source/hashes and mapping notes are archived in
workbook-range-filter-read-model-retirement.json. The focused case passes
(.tmp/header822-focused.log). No current production behavior changed.

Validation passes: all 1,799 session tests / 319 files, session/app builds,
root architecture/parity checks and git diff --check. Evidence:
.tmp/header822-session.log, .tmp/header822-build.log and .tmp/header822-check.log. Eight legacy facets and
final architecture/adapter review remain open. Checkpoint 818 remains the latest
full workspace/browser verification; performance optimization stays deferred.

## Increment 823 — table filter read-model migration

Migrated the original Status/Amount Open10 Closed20 Open30 filtering fixture and
Pending30 Open10 Closed20 sorting fixture. Current coverage preserves header
labels/flags, target criteria, hidden rows, unavailable range-filter clearing,
menu criterion/sort metadata, Closed/Open/Pending row order and undo/redo.
Stable table/column IDs replace the old target-plus-column shape. Adds exact
document history, explicit range-filter isolation and hidden-header controls/menu
unavailability. Both focused cases pass (.tmp/tablefilter823-focused.log).

Removed getHeaderModels/getTargetHeaderMenuModel and the two orphaned header
builders after migrating their callers. The build caught the newly unused
shouldShowFilterHeaderRegion helper; it and its sole-use import were also removed. Remaining menu and mutation APIs retain
callers. Source/hashes and mappings are archived in
workbook-table-filter-integration-retirement.json. No current production behavior
changed. Eight legacy facets and final architecture/adapter review remain open.

All 1,799 session tests / 320 files, session/app builds, root architecture/parity
checks and git diff --check pass.
Validation evidence: .tmp/tablefilter823-session.log,
.tmp/tablefilter823-build-final.log and .tmp/tablefilter823-check.log. Checkpoint 818
remains the latest full workspace/browser verification; performance work stays
deferred.

## Increment 824 — filter draft/command callback retirement

Migrated the original French 1,5 / 3 / 12,5 condition fixture. Current coverage
retains numeric operator order/value requirements, equals default, initial value
selection, greaterThan 2,5 parsing to 2.5, apply/clear and invalid-command
rejection. The current models expose plain data and serializable descriptors;
criterion equality is asserted directly on the resulting data. Exact document
undo/redo and filtered-row outcomes are also covered.

The initial regression reproduced stale copy-outline publication through the
semantic range-filter route (.tmp/draft824-repro.log). Range filter/sort and table
filter submissions now capture the existing shared clipboard epoch. Three
focused cases pass (.tmp/draft824-focused.log), including atomic old-outline
dismissal, pending/subscriber copies and unchanged/rejected preservation for
both table and range filters.

Removed eleven legacy methods, five private callback/model helpers, the header
command validator, an orphaned clear-filter forwarding helper and the entire
filter-header-model.ts module. Remaining mutation methods still have callers.
Removed two stale test imports after the build identified them. Exact removed
source/hashes are in workbook-filter-menu-draft-retirement.json.

All 1,801 session tests / 321 files, 21 workspace table UI cases and root checks
pass (.tmp/draft824-session.log, .tmp/draft824-dom.log,
.tmp/draft824-check.log). Session/app builds and git diff --check also pass
(.tmp/draft824-build-final.log). The bundle measures 4,295,201 raw / 1,108,740
gzip bytes, 790 over the unchanged gzip ceiling; other limits pass
(.tmp/bundle824.log).
Eight legacy facets and final architecture/adapter review remain open;
checkpoint 818 remains the latest full workspace/browser verification.
Performance optimization stays deferred.


## Increment 825 — orphaned filter callback types

Removed nine unused legacy filter display/header/menu declarations and eight
public re-exports after checking every source consumer. Removed their five
orphaned type imports. Current filter read models, menu utilities and semantic
command descriptors remain unchanged. Exact removed source and SHA256 hashes
are recorded in workbook-filter-callback-types-retirement.json.

Root checks and session, renderer and app builds pass. Six current filter
regressions across three files pass (.tmp/types825-focused.log); root check and
session build logs are .tmp/types825-check-final.log and
.tmp/types825-session-build.log. git diff --check passes. This is a type-only
cleanup; no performance optimization or budget changes were made. Increment
824 remains the latest bundle measurement and checkpoint 818 remains the latest
full workspace/browser verification. Eight legacy facets and final
architecture/adapter review remain open.


## Increment 826 — range filter mutation coverage

Moved six original integration fixtures onto the current session: multi-select
values including blanks, compound text conditions, value and fill-color sorts,
clearing filters while preserving manual row hiding, and automatic filter
reapplication after cell edits. Every scenario now verifies exact document
undo/redo; sort cases also verify complete row values and color movement.
Current oneOf definitions preserve submitted value order and cell formatting
canonicalizes hexadecimal color casing. These representation differences are
recorded alongside the exact original source and hashes in
workbook-range-filter-mutations-retirement.json; visible matching is preserved.

Retired applyRangeFilter, canClearRangeFilters and clearRangeFilters from the
legacy session interface/implementation, plus six orphaned filter helpers and
the old cases. Five legacy filter methods remain, used by seeded mutation and
native/XLSX roundtrip tests; those consumers must be migrated before removal.

Six focused cases and all 1,801 session tests / 322 files pass
(.tmp/filter826-focused-final.log, .tmp/filter826-session.log). Root checks pass
(.tmp/filter826-check.log). Session/app builds and git diff --check pass
(.tmp/filter826-build.log). Checkpoint 818 remains the latest full workspace/browser
verification. Performance optimization and budget changes remain deferred;
increment 824 is the latest bundle measurement. Eight legacy facets and final
architecture/adapter review remain open.


## Increment 827 — current native/XLSX table sort roundtrips

Migrated the original 24x14 MutationTable sort/filter fixture in both adapters.
The current session creates Bravo/Alpha/Charlie rows, relative amount formulas,
Alpha formatting/note/hyperlink, and list validation, then filters Charlie and
sorts through current header command descriptors. Both tests verify exact
undo/redo before exporting. Native v2 preserves the whole document exactly;
XLSX checks the complete fixture grid, recalculated formula values, table
columns/style/filter, validation, merges and borders with no diagnostics.
Legacy native envelope compatibility remains outside the requested scope.

Removed the two old fixture functions/registrations and the now-unused legacy
setFilterTargetColumnCriterion interface, implementation and helper. Exact
removed source/hashes and coverage mapping are in
workbook-filter-roundtrip-retirement.json. Four sort methods remain in the
filter facet; their seeded mutation and rejection cases still require migration.

Both focused roundtrips and complete adapter suites pass: 91 native tests / 27
files and 127 XLSX bridge tests / 21 files (.tmp/roundtrip827-msheet-format.log,
.tmp/roundtrip827-workbook-xlsx.log). Root checks pass
(.tmp/roundtrip827-check.log). Session and both adapter builds pass (.tmp/roundtrip827-build.log), as does
git diff --check.
Checkpoint 818 remains the latest full workspace/browser verification. Eight
legacy facets and final architecture/adapter review remain open. No performance
optimization or budget changes were made; gaps remain deferred for later review.


## Increment 828 — filter facet retired

Moved all remaining legacy filter sort callers onto current-session coverage.
The original four replayable seeds retain ascending/descending permutations,
complete row values, notes and links, physical manual-hidden rows and recomputed
filter-hidden rows. Each checks exact document undo/redo. Eight value/color sort
rejection cases retain the original merged region, same-sheet pivot result,
SEQUENCE spill and invalid filter-column boundaries; they additionally check
unchanged workbook identity, history, selection, clipboard capture/outline and
absence of changed workbook publications. The spill fixture explicitly installs
the full formula pack before verifying its calculated child value.

Removed filter-session.ts and filter-actions.ts completely, plus facet wiring,
interface and public exports. Removed migrated sort-only tests and only the sort
parts of mixed paste/sort cases, leaving paste coverage intact. Exact removed
source and hashes are in workbook-filter-facet-retirement.json. There are no
remaining source references to the deleted modules or filter facet API. Seven
legacy facets remain: clipboard, editor, pivotTables, selection, sheetObjects,
sheets and structural.

All twelve focused cases and all 1,807 session tests / 323 files pass
(.tmp/filter828-focused-final.log, .tmp/filter828-session.log). Root checks,
session/app builds and git diff --check pass (.tmp/filter828-check.log and
.tmp/filter828-build.log). Checkpoint 818 remains the
latest full workspace/browser verification. Final architecture/adapter review
and remaining source retirement are still open. Performance optimization and
budget changes remain deferred.


## Increment 829 — full verification checkpoint

All workspace builds/root checks and 11,637 tests / 1,673 files / 37 workspaces
pass, including 974 app tests / 145 files. All 193 compiled-browser cases /
12 groups / 3,005 assertions pass sequentially against that build without retries.
See workbook-acceptance-829.json and its retained logs. The digest of 3,547 source,
config and test files is unchanged throughout verification. Legacy inventory is
now 26 non-test session files importing the old workbook and seven facets; the
filter facet has joined toolbar and table in retirement. Final source retirement
and architecture/adapter review remain open. Bundle gzip exceeds the unchanged
ceiling by 790 bytes, unchanged from increment 824; optimization remains deferred.


## Increment 830 — editor facet retired

Migrated the three remaining editor consumers: the original A/B selection with
blocked insertion during a draft and deletion after cancel, the 1/2 copy with
formula/add/skip-blanks/transpose preview A1:A2 to D4:E4, and the East/West
Region/Units/Sales Pivot fixture with an unrelated temporary edit at J11.
Current coverage verifies draft preservation, disabled read-model commands,
exact document history and late worker output isolation.

The async fixture follows the established current-session undo policy: undo
cancels the pending totals computation, instead of rebasing the old legacy
command. Late output cannot publish; explicitly resubmitting totals changes only
the Pivot and supports exact undo/redo without restoring the unrelated cell.
This architectural difference is recorded with the exact removed source/hashes
in workbook-editor-facet-retirement.json.

Removed editor-session.ts, its public API/export and facet wiring, the old
single-cell-history wrapper, orphaned withCellHistoryResult helper and
CellHistoryEntry variant and its unreachable restore branch. The existing formula-mode predicate remains in the
legacy sheet-switch context until that consumer is retired. Six legacy facets
remain: clipboard, pivotTables, selection, sheetObjects, sheets and structural.

Three focused cases and all 1,807 session tests / 324 files pass
(.tmp/editor830-focused.log, .tmp/editor830-session-final.log). Root checks pass
(.tmp/editor830-check-final.log). Type checking identified the unreachable
single-cell restore branch after removing its union variant; its source is also
archived. Session/app builds and 90 focused regressions / four files pass after that
removal (.tmp/editor830-build-repaired.log and
.tmp/editor830-repaired-focused.log). git diff --check passes. Checkpoint 829 remains the latest full
workspace/browser verification. Performance optimization remains deferred;
remaining source retirement and final architecture/adapter review stay open.


## Increment 831 — unused structural routes

Audited all consumers and removed nine unused legacy structural methods:
group/ungroup rows and columns, hide/show columns, insert columns right/rows
below, and setRowHeight. Removed their command union variants, execution and
snapshot-parser routes, eight action helpers and the orphaned outline-selection
helper. Removed the unused isSpreadsheetStructuralCommand wrapper while keeping
the defensive parser used by remaining dispatch callers. Current-session
structural commands and still-used old dialog/outline routes are unchanged.
Exact removed source/hashes are in workbook-structural-unused-api-retirement.json.

Initial tests/type checking caught removal of the shared return in the parser
when its last unused fallthrough case was deleted. Restored that return for all
surviving no-argument commands; retained failures are in
.tmp/structural831-session.log and .tmp/structural831-build.log. Final validation
results: all 1,807 session tests / 324 files, root checks, session/app builds
and git diff --check pass (.tmp/structural831-session-final.log,
.tmp/structural831-check.log and .tmp/structural831-build-final.log). Six legacy facets remain; remaining structural
callers include cell-shift dialog and rejection coverage, row visibility,
row/column mutation and a column-width paste fixture. Checkpoint 829 remains the
latest full workspace/browser verification. Performance optimization and budget
changes remain deferred; final retirement and architecture/adapter review are open.


## Increment 832 — cell-shift dialog retirement

Migrated all six original cell-shift-session cases into eight guarded current
session cases. Preserved A2:C2 model ordering/defaults; C2:E3 row and B4:C6
column selections with original insertion/deletion fixtures; 10/20 plus =A1
formula retargeting and clipboard dismissal; the Name/Value table boundary; and
the East/West Region/Units/Sales Pivot generated-region guard. Current dialog
availability is explicitly prepared asynchronously. Whole-axis mutations now
verify exact document undo/redo, and rejected table/Pivot commands preserve
workbook/history/selection. All eight focused cases pass (.tmp/dialog832-focused.log).

Removed the old cell-shift-session.test.ts, two dialog APIs, five dialog types
and public exports, four private dialog helpers and orphaned imports. Exact
removed source and hashes are in workbook-cell-shift-dialog-retirement.json.
The lower-level legacy shift read model remains for delete-cells invariant
consumers; no current product implementation changed in this increment.

All 1,809 session tests / 324 files, root checks, session/app builds and
git diff --check pass (.tmp/dialog832-session.log, .tmp/dialog832-check.log
and .tmp/dialog832-build.log). Six legacy facets and final architecture/adapter
review remain open. Checkpoint 829 remains the latest full workspace/browser
verification. Performance optimization and budget changes stay deferred.


## Increment 833 — row visibility and width integration retirement

Moved four original integration fixtures into three guarded current-session
cases: hiding row 2 and selecting/showing adjacent row 3 with exact history;
filter-hidden rows 2/4 remaining separate from manual visibility; and copying
140/default column widths over 80/160 at D5:E5 without changing cell data.
All three focused cases pass (.tmp/axis833-focused-final.log).

The navigation mapping is explicit: current selectCell retains the requested
coordinate, while directional navigation skips filter-hidden rows. The test
asserts both directions and checks no-op manual show. Legacy setActiveCell
immediately normalized a hidden coordinate. Current filtered rows are derived
from a real filter definition, rather than authored directly. The original
expectation failure is retained in .tmp/axis833-focused.log; the replacement
preserves product navigation behavior without changing explicit selection APIs.

Removed hideRows, showHiddenRows and setColumnWidth methods/command routes,
their legacy fixtures, two visibility helpers and the unused adjacent-hidden
segment helper/type. The shared no-argument parser return remains intact. Exact
removed source, hashes and mapping differences are in
workbook-axis-legacy-integration-retirement.json.

All 1,808 session tests / 325 files, root checks, session/app builds and
git diff --check pass (.tmp/axis833-session.log, .tmp/axis833-check.log and
.tmp/axis833-build.log). Six legacy facets and final architecture/adapter review
remain open; checkpoint 829 is the latest full workspace/browser verification.
Performance optimization and budget changes remain deferred.


## Increment 834 — unused structural outline routes

Traced the renderer's outline overlay: workbook-outline-overlay.ts replaces
geometry-layer placeholder commands with captured descriptors from the current
getWorkbookOutlineReadModel. No consumer dispatches those placeholders to the
old structural session. Removed its two outline command variants, execution and
parser branches, collapse/level helpers, selection-reconciliation/hidden-axis
helpers and orphaned axis types. Removed the unused unconditional-history
context/callback from structural actions, facet and construction wiring.
Renderer geometry and current outline commands remain unchanged. Exact source
and hashes are in workbook-structural-outline-retirement.json.

All 1,808 session tests / 325 files, 12 renderer outline tests / two files,
root checks, session/app builds and git diff --check pass
(.tmp/outline834-session.log, .tmp/outline834-renderer.log,
.tmp/outline834-check.log and .tmp/outline834-build.log). The old structural facet
now contains only cell/row/column insertion/deletion and its remaining shift
read model/dispatch support. Six legacy facets and final architecture/adapter
review remain open. Checkpoint 829 is the latest full workspace/browser
verification. Performance optimization and budget changes remain deferred.


## Increment 835 — whole-axis integration migration

Moved the final three navigation/semantic integration cases onto the current
session. The 10/20/SUM fixture preserves whole-row selection and expands the
Input named range. The original North/South Pivot moves its same-sheet source
and row-6 anchor safely, restores exactly through history, and rejects row-8
insertion into its generated result without history/selection changes. The
manual row/column and filter-hidden fixture retains original index transforms
through row and column insertion/deletion. Derived filtering uses an authored
headerless criterion so deleting the first two rows retains the filter; direct
filteredRows authoring is no longer used. All cases add exact document undo/redo.

Removed the now-empty legacy navigation/semantic describe block and its two
orphaned Pivot imports. Exact source/hashes and coverage mapping are in
workbook-axis-splice-integration-retirement.json. Whole-axis legacy mutation
callers now remain only in object-structural-integrity.test.ts; that broader
fixture still needs migration before the APIs can be retired.

All 1,808 session tests / 326 files and root checks pass
(.tmp/splice835-session.log, .tmp/splice835-check.log). Type checking required
an explicit successful name-ID guard in the replacement test. The three focused tests, session/app builds and git diff --check pass
(.tmp/splice835-focused-final.log and .tmp/splice835-build-final.log).
Six facets and final architecture/adapter review remain open. Checkpoint 829 is
the latest full workspace/browser verification. Performance optimization and
budget changes remain deferred.


## Increment 836 — object axis integrity and structural API retirement

Moved the four source/report whole-row and whole-column integrity cases to the
current session. They preserve table and filter criteria, Pivot source ranges,
chart categories and explicit series/title/name sources, report anchors, durable
identities, semantic chart values and history. Exact document restoration is also
checked for each undo/redo. A new deletion is a new evaluation epoch; it restores
the baseline object semantics, while redo restores its own exact document.

Extracted the existing current sheet-history setup into a shared current-runtime
fixture. Current keyed worksheet filters and chart category text are adapted in
the test snapshot. The remaining four legacy Pivot/object movement cases remain
covered in their original test. Removed all four obsolete whole-axis structural
facet APIs and command routes, the now-unused structural-actions.ts module, and
its selection context wiring. Exact prior sources and mapping are archived in
workbook-object-axis-integrity-retirement.json.

The full session suite passes: 1,808 tests / 327 files
(.tmp/object836-session.log). Root checks pass (.tmp/object836-check.log).
All nine final focused tests, session/app builds and git diff --check pass
(.tmp/object836-focused-final.log and .tmp/object836-build-final.log).
Six legacy facets and the final architecture/adapter review remain open.
Checkpoint 829 remains the latest full workspace/browser verification.
Performance optimization remains deferred; the user reaffirmed this priority
on 2026-09-27. Existing targets are unchanged.


## Increment 837 — object movement integrity migration

Migrated the remaining four object-integrity cases onto current semantic commands.
The Pivot moves to Archive C9 while its source, PivotChart and slicer bindings
remain stable. The chart, PivotChart and slicer each move by the original +7/+11
pixel offsets without changing cell anchor, dimensions, durable identity or
resolved chart values. Each case now checks exact document undo/redo as well as
the original cross-object snapshot invariants.

Deleted the obsolete object-structural-integrity test and its unreferenced legacy
fixture. Removed the legacy moveObject/resizeObject methods, command variants,
dispatch routes and guards. The current chart/image/slicer anchor suites cover
resizing, queued input ownership and stale gestures. updateObjectAnchor remains
required by the legacy package integration test and was retained. Prior source,
hashes and coverage mapping are in workbook-object-movement-integrity-retirement.json.

All 1,808 session tests / 327 files and root checks pass
(.tmp/object837-session.log, .tmp/object837-check.log). Type checking identified
an obsolete mutable SheetObject annotation in the replacement test; it now uses
the current immutable snapshot type. Final session/app builds and git diff --check
pass (.tmp/object837-build-final.log). Six legacy facets and final architecture/adapter
review remain open. Checkpoint 829 remains the latest full workspace/browser
verification; performance optimization and budget changes remain deferred.


## Increment 838 — chart lifecycle and renderer command cleanup

Migrated the legacy package chart lifecycle contract: C4 creation with +12/+12
anchor offsets, selected-object/object-list readback, anchor update to X=48 and
width=512, selected duplication, deletion, and history. Current insertion receives
renderer-owned placement explicitly. The new guarded test also verifies exact
document undo/redo after creation, placement, duplication and deletion.

Removed the final legacy updateObjectAnchor method, command variant and dispatch
route. Tracing the renderer found an unused command model that manufactured old
select/delete/duplicate/anchor descriptors with a no-op dispatcher. Removed that
model, callback source, factories and public type export. Kept the original
rectangle-to-anchor geometry assertion directly against the renderer helper.
Current chart/image/slicer drag tests continue to verify actual typed anchor
commands, resizing and invalid gestures. Prior source/hashes and mapping are in
workbook-object-lifecycle-retirement.json.

All 1,808 session tests / 328 files, 396 renderer tests / 88 files and root checks
pass (.tmp/lifecycle838-session.log, .tmp/lifecycle838-renderer.log,
.tmp/lifecycle838-check.log). Session/renderer/app builds and git diff --check
pass (.tmp/lifecycle838-build.log). Six legacy facets and final architecture/adapter
review remain open. Checkpoint 829 remains the latest full workspace/browser
verification. Performance optimization and budget changes remain deferred.


## Increment 839 — chart history during pending Pivot computation

Migrated both remaining blank-chart creation consumers: undo and redo of an
unrelated chart while Pivot totals computation is pending. Current history
intentionally cancels the pending command instead of adopting the legacy rebase
behavior. The replacement holds computation, verifies one cancellation and the
canceled result, awaits the late output and confirms no document/history changes,
then submits a fresh totals update and checks exact undo/redo. Chart absence or
presence is preserved throughout each respective history scenario. This extends
the editor-history cancellation coverage from increment 830 to both chart undo
and redo.

Removed createChartObject, duplicateObject and deleteObject from the legacy facet,
including command variants, dispatch routes and guards. Their lifecycle coverage
runs through current commands in increment 838. Standalone workbook APIs remain
where still used. Exact removed source, hashes and the explicit history semantic
difference are recorded in workbook-pivot-chart-history-retirement.json.

All 1,808 session tests / 329 files, root checks, session/app builds and
git diff --check pass. Logs: .tmp/pivotchart839-focused.log,
.tmp/pivotchart839-session.log, .tmp/pivotchart839-check.log and
.tmp/pivotchart839-build.log. Six legacy facets
and final architecture/adapter review remain open. Checkpoint 829 remains the
latest full workspace/browser verification. Performance optimization and budget
changes remain deferred.


## Increment 840 — chart defaults and advanced editor contract migration

Moved three original chart integration fixtures to the current insertion read
model and chart editor. The original Month/Jan/Feb/Mar wide fixture preserves
row orientation, single-cell current-region expansion, empty-chart defaults,
first-range orientation inference, retained orientation after replacing a range,
and explicit cross-sheet sources. The Jan/10 fixture preserves display defaults
and the data-label/gridline/value-axis patch. The Month/Revenue Jan10 Feb15 table
fixture preserves named/table options, column identities, axis limits/major unit,
data labels, hidden-row policy, legend placement, secondary line series, explicit
X range, title visibility, palette and named-range source switching.

Current editor field-specific commands replace the legacy generic chart-spec
patch; all original advanced settings are asserted together. Added exact document
history for display, source replacement, cross-sheet and named-source changes,
and the complete advanced-edit sequence. Removed the three old test bodies;
other chart tests still use the legacy APIs. Exact source and coverage mapping
are in workbook-chart-editor-options-retirement.json.

All 1,808 session tests / 330 files, root checks, session/app builds and
git diff --check pass. Logs: .tmp/chart840-focused.log, .tmp/chart840-session.log,
.tmp/chart840-check.log and .tmp/chart840-build.log. Six legacy facets and final
architecture/adapter review remain open. Checkpoint 829 remains the latest full
workspace/browser verification. Performance optimization and budget changes
remain deferred.


## Increment 841 — fresh workspace and compiled-browser acceptance

All workspace builds/root checks and 11,638 tests / 1,680 files / 37 workspaces
pass, including 974 app tests / 145 files. All 193 compiled-browser cases /
12 groups / 3,005 assertions pass sequentially against the finished build without
retries. See workbook-acceptance-841.json, .tmp/full-workspace-841.log and
.tmp/release841-browser.log. The digest of 3,552 source/config/test files is
unchanged throughout verification.

The inventory now records 24 non-test session files importing the old workbook
and six legacy facets. Editor and whole-axis structural retirement, object
movement/lifecycle migrations, and renderer command callback cleanup are included
in this checkpoint. Final source retirement, schema/adapter review and remaining
architecture acceptance remain open. Bundle gzip exceeds the unchanged ceiling
by 790 bytes, unchanged from checkpoint 829; all other bundle limits pass.
Performance optimization remains deferred; no targets were relaxed.


## Increment 842 — circular category contracts and command retirement

Four guarded current cases replace five overlapping legacy cases. The original
Jan/Feb fixture retains default colors, #ABC normalization, invalid index/color
rejection, reset and exact history. Both Pie and Doughnut retain the A/B/C logical
indexes and legend colors through manual row hiding and authored filtering;
rendered categories remain indexes 0/2. The original Revenue/Cost/Plan fixture
rejects adding a Pie series atomically and permits the Plan series on Doughnut.

Current editor read models intentionally expose hidden categories and dormant
series. Existing chart-type code/tests preserve those series for later type
changes. The initial migrated assertion caught this difference: current Pie
renders one series but its editor retains Revenue and Cost; switching to Doughnut
restores Cost alongside Revenue and the added Plan. These behaviors are now
explicit assertions. No product behavior was changed to imitate the old projection.

Removed the now-unreferenced legacy setChartCategoryColor facet method, command
variant/dispatch/guard, command-session helper and circular invariant fixture.
The four tests include exact document undo/redo and unchanged history on rejected
commands. Original source/hashes and migration differences are recorded in
workbook-circular-chart-retirement.json.

All 1,807 session tests / 331 files, root checks, session/app builds and
git diff --check pass. The one-test reduction merges overlapping original Pie
fixtures while retaining both Pie/Doughnut invariant coverage. Logs:
.tmp/circular842-focused-final.log, .tmp/circular842-session.log,
.tmp/circular842-check.log and .tmp/circular842-build.log. Six legacy facets and
final architecture/adapter review remain open. Checkpoint 841 remains the latest
full workspace/browser verification. Performance optimization remains deferred.


## Increment 843 — durable chart-series identity migration

Migrated thirteen cases: original series visibility/color/style/history and
reversible Pie conversion across column, bar, line, area, scatter and doughnut,
plus the sourceful user-authored semantic-key case. Original Category/Hidden/
Visible/X values, explicit colors/line styles, Scatter X references, retained
presentation indexes, renderer results and preferred series order remain asserted.
Every scenario adds exact document undo/redo checks.

Current editor rows retain hidden definitions: Visible is index 1 rather than
legacy visible-only index 0. The tests explicitly check both editor rows and the
single visible rendered series before editing. Pie retains dormant series and
restores Visible/Hidden order when converted back. Current Bubble conversion
records range.layout=bubble while retaining the original sheet/range/orientation
and arbitrary semantic key. These architecture differences are explicit checks.

Removed the old test families and their now-unreferenced series fixture/type
matrices. Other chart APIs retain callers and remain intact. Exact prior source,
hashes and mapping are in workbook-chart-series-identity-retirement.json.
All 1,807 session tests / 332 files and root checks pass. Type checking caught
a replacement test passing immutable snapshot data as a mutable chart definition;
the fixture now reconstructs its exact range definition explicitly. All thirteen
final focused cases, session/app builds and git diff --check pass. Validation logs:
.tmp/series843-focused-final.log, .tmp/series843-session.log,
.tmp/series843-check.log and .tmp/series843-build-final.log. Six legacy facets and final
architecture/adapter review remain open. Checkpoint 841 remains the latest full
workspace/browser verification. Performance optimization remains deferred.


## Increment 844 — final shared Bubble invariant migration

Migrated all three remaining shared chart-invariant cases with their original
fixtures/assertions. Independently projected vertical and horizontal X/Y/size
ranges retain A/C versus A/B/C point/category alignment after hiding a row.
Inferred Bubble roles preserve Authored Y color/name/style, sample indexes,
X/Y/size values and canonical series ordering through hidden-all-data Pie and
back. Explicit cross-sheet, source-less Bubble roles preserve their ranges,
category labels and exact restored chart through the same conversion/history.
Added exact document restoration for visibility and final type transitions.

The test-local comparison helper projects current point records into the original
value-array assertions; mutation and renderer inputs use current public APIs.
Deleted chart-invariants.test.ts and helpers/chart-invariants.ts after their prior
families migrated in 842/843. Original source/hashes and mapping are in
workbook-bubble-invariants-retirement.json. Other legacy chart consumers remain.

All 1,807 session tests / 332 files and root checks pass. Type checking caught
an unused objectId left by the migration; it was removed. Final session/app builds
and git diff --check pass. Build logs:
.tmp/bubble844-build-final.log. Test/check logs: .tmp/bubble844-focused-final.log,
.tmp/bubble844-session.log and .tmp/bubble844-check.log. Six legacy facets and final
architecture/adapter review remain open. Checkpoint 841 remains the latest full
workspace/browser verification. Performance optimization remains deferred.


## Increment 845 — chart series control integration migration

Migrated three original editor fixtures. The Month/Revenue/Cost/Plan data retains
combination capability lists, Scatter secondary-axis requirements, Bar override
normalization, and granular add/category/name/reorder/remove commands with the
same range labels and resolved values. The Label/First/Area/Scatter/X/New X fixture
retains visible presentation identities while changing Area axis/type/name and
Scatter X range/style without altering hidden First presentation.

Current editor rows include hidden definitions, so Area/Scatter are positions 1/2.
Current style materialization also stores First's already-resolved #111111 color
explicitly; the migrated assertion checks this field plus identical style and
editor appearance. Exact document undo/redo now covers the complete command
sequences. Removed three legacy test bodies; other callers still need their
helper and APIs. Exact source/hashes and mapping are recorded in
workbook-chart-series-controls-retirement.json.

All 1,807 session tests / 333 files, root checks, session/app builds and
git diff --check pass. Logs: .tmp/controls845-focused-final.log,
.tmp/controls845-session.log, .tmp/controls845-check.log and
.tmp/controls845-build.log. Six legacy facets and
final architecture/adapter review remain open. Checkpoint 841 remains the latest
full workspace/browser verification. Performance optimization remains deferred.


## Increment 846 — first-visible Pie conversion migration

Migrated the original Category/Hidden/Visible fixture for both authored and
implicit series into guarded current-runtime tests. Both retain first-visible
Pie selection, durable series ordering, authored styles, restoration of implicit
series definitions on undo, and conversion to Scatter with both series restored.
Showing the hidden column leaves Pie rendering Visible only. Exact document
undo/redo covers type conversions and visibility.

Visibility now runs through session commands and owns a history entry; the tests
explicitly undo and redo it instead of mutating the legacy engine outside history.
Removed the two superseded legacy test bodies. Exact original source, hashes and
mapping are in workbook-pie-visible-retirement.json. Other legacy chart callers
still require their shared helper and APIs.

All 1,807 session tests / 334 files, root checks, session/app builds and
git diff --check pass. Logs: .tmp/pie846-focused.log, .tmp/pie846-session.log,
.tmp/pie846-check.log and .tmp/pie846-build.log. Six legacy facets and final
architecture/adapter review remain open. Checkpoint 841 remains the latest broad
workspace/browser verification. Performance optimization remains deferred;
existing gaps are retained in workbook-deferred-performance.md.


## Increment 847 — chart option patches and numeric roles

Migrated three original fixtures through current session insertion/editor APIs.
Month/Revenue/Cost/Plan retains successive maximum/minimum axis patches, legend
position and display options. The replacement additionally compares the entire
chart to prove unrelated configuration is unchanged. Numeric Scatter retains
category labels 1/10/1000 and Y values 2/5/8. Bubble retains independent X=C2:C3,
Y=B2:B3 and size=D2:D3 ranges, editor capabilities and resolved point values.
Each test checks exact document restoration for every undo and redo entry.

The initial Bubble replacement mistakenly constrained the entire editor series
array to one entry. The original asserted only series[0]; the final replacement
preserves that assertion and allows the existing additional editor series. No
product behavior changed. Removed the three superseded legacy test bodies;
shared helpers/APIs still have callers. Exact source/hashes and mapping are in
workbook-chart-options-roles-retirement.json.

All 1,807 session tests / 335 files, root checks, session/app builds and
git diff --check pass. Logs: .tmp/options847-focused-final.log,
.tmp/options847-session.log, .tmp/options847-check.log and
.tmp/options847-build.log. Six legacy facets and final architecture/adapter
review remain open. Checkpoint 841 remains the latest broad workspace/browser
verification. Performance optimization remains deferred; existing gaps remain
in workbook-deferred-performance.md.


## Increment 848 — cross-sheet Bubble editing fixes and retirement

Migrated four original fixtures: source-derived Metadata Y naming with explicit
cross-sheet roles; duplicated metadata indexes with distinct legacy styles and
a hidden first role sheet; source-less role clear/restore; and explicit roles
while the global source is hidden. Preserved exact ranges, names, styles, durable
presentation identities and point values. Added exact document history for all
role edits and visibility changes. Original source/hashes and mappings are in
workbook-bubble-cross-sheet-retirement.json.

The first fixture exposed two current-session defects. The editor chose the
global source Y range over an explicit Bubble Y range, despite the runtime
correctly resolving explicit Y data. Clearing Bubble Y was also rejected. The
read model now honors explicit Bubble Y and reports its override; the command
allows Bubble Y clearing and preserves the source label reference before
detaching sourceIndex. Blank reference drafts support clearing existing Bubble
Y. Ordinary charts still reject Y clearing, and adding a series still requires
a range. UI routes blank drafts through this semantic reference command.

Added draft regressions for implicit Bubble role retention and exact history,
blank new-series rejection, and ordinary draft/direct-command rejection without
publication. An older current-runtime test incorrectly required Bubble Y clear
to fail; changed its invalid input to a two-dimensional Y range, retaining
rejection coverage. Other invalid, stale, editing and protected checks remain.

All 1,809 session tests / 336 files, 21 app chart DOM tests, root checks,
session/app builds and git diff --check pass. Final evidence:
.tmp/cross848-session-final.log, .tmp/cross848-app.log,
.tmp/cross848-check-final.log, .tmp/cross848-build.log and
.tmp/cross848-session-build-final.log. Focused failure evidence is retained in
.tmp/cross848-focused.log; focused successful cases in
.tmp/cross848-focused-final.log preceded the added override/data assertion,
which passes in the final full session run. Six legacy facets and final
architecture/adapter review remain open. Checkpoint 841 remains the latest broad
workspace/browser run; these changes have focused app validation. Performance
optimization remains deferred.


## Increment 849 — remaining inferred Bubble integration retirement

Migrated all eleven remaining sheet-object-chart-session cases and removed the
legacy test file plus its two local fixture helpers. Twelve current-runtime cases
retain the original Month/Revenue/Cost/Plan, transposed month and Bank/Balance/Cost/
Unique fixtures. They cover inferred ranges/names, presentation-only edits to the
Y slot, conversion back to three ordinary series, hidden-all-data editing, hidden
Y columns, adding an explicit size range, materializing a name-linked Y range,
hidden edge rows, offset X alignment, and a filtered middle-row gap. Exact document
history covers every command. The additional case checks a genuinely source-indexed
Y definition alongside the current materialized explicit-Y representation.

Current inferred-role materialization stores an explicit valuesSource in place of
sourceIndex; visibility and alignment assertions retain the same original values.
The indexed hidden-Y projection returns null, while explicit Y ranges produce an
empty series array. Both retain editor ranges and restore the exact original
points/color when shown. Current style materialization explicitly retains Plan's
effective #fbbc04 color. These differences and exact deleted sources/hashes are
recorded in workbook-bubble-inference-retirement.json. Other legacy chart callers
remain in SpreadsheetSession.test.ts, so their APIs are not removed prematurely.

All 1,810 session tests / 336 files, root checks, session/app builds and
git diff --check pass. Type checking caught the optional chart type in the fixture
annotation; the final build uses NonNullable. Evidence:
.tmp/inferred849-focused-final.log, .tmp/inferred849-session.log,
.tmp/inferred849-check.log and .tmp/inferred849-build-final.log. Six legacy facets
and final architecture/adapter review remain open. Checkpoint 841 remains the
latest broad workspace/browser run; increment 848 additionally verified 21 app
chart DOM cases for the Bubble fixes. Performance optimization remains deferred.


## Increment 850 — atomic chart data configuration and legacy API removal

Migrated four original bulk chart configuration fixtures. The current session
now exposes session.setChartDataConfiguration to replace series and category
source in one validated workbook transaction/history entry. It preserves existing
chart presentation, normalizes series combinations, checks vector references and
full-source indexes, rejects ordinary duplicate indexes, and accepts Bubble
duplicate metadata indexes when explicit roles are present. Pie retains its
single-series restriction; PivotChart configuration remains source-managed.

Original assertions retain Expenses/Revenue/Forecast colors, ordering, live
Gross sales/Plan names and North/West categories; unequal independent series and
category lengths; explicit Bubble point values; full configured indexes 0/1/2
and rejected index 3. Exact document history now covers configuration and
separate session-owned cell edits. Additional regressions check invalid vectors,
missing name sheets, empty/duplicate/index-invalid definitions, stale revisions
and editing rejection without publication.

Removed the old configuration method from chart commands and the sheet-object
facet, its interface/descriptor/dispatch/guard, four old test cases, and the
getChartSourceSheetId helper left unused by removal. Full pre-edit source
snapshots/hashes and mappings are in workbook-chart-configuration-retirement.json.
Other legacy chart APIs still have callers.

All 1,811 session tests / 337 files, root checks, session/app builds and
git diff --check pass. Evidence: .tmp/config850-focused-final.log,
.tmp/config850-session.log, .tmp/config850-check-final.log and
.tmp/config850-build-final.log. Type checking identified the now-unused helper
before the final successful builds. Six legacy facets and final architecture/
adapter review remain open. Checkpoint 841 remains the latest broad workspace/
browser run. Performance optimization remains deferred.


## Increment 851 — selection chart integration and four legacy APIs retired

Migrated the last chart case in SpreadsheetSession.test.ts. The original
Month/Revenue/Cost fixture retains selection-based insertion and selected identity,
live value updates, column/row orientation, chart type choices, palette/custom
colors, title/legend settings, normalized nested fill/line/marker styles, resets,
and source-range edits. Exact document history now covers the complete sequence
including insertion and cell mutation. The legacy test file retains its clipboard
case. Seeded and PivotChart consumers still use other old chart APIs.

The current panel carried an unused dataMapping field hardcoded to null. Removed
it from the current panel contract and the old null assertion. The original
category/series-label and B2:C3 value mapping assertions now verify current
chartSeriesDefinitions category, values and name-cell references directly.
No UI consumed the removed field.

Removed legacy setChartSeriesStyle, setChartLegendVisible, setChartSourceOrientation
and setChartSourceRange interfaces/implementations/descriptors/dispatch/guards,
plus the chart-command orientation helper and unused type imports. The separate
sheet-object insertion orientation helper remains used. Exact pre-edit sources,
hashes and mapping are in workbook-chart-selection-retirement.json.

All 1,811 session tests / 338 files, 21 app chart DOM tests, root checks,
session/app builds and git diff --check pass. Evidence:
.tmp/selection851-focused-final.log, .tmp/selection851-session-final.log,
.tmp/selection851-app.log, .tmp/selection851-check-final.log and
.tmp/selection851-build-final.log. Initial validation caught the obsolete null
assertion and newly unused helper/imports before final checks. Six legacy facets
and final architecture/adapter review remain open. Checkpoint 841 remains the
latest broad workspace/browser run. Performance optimization remains deferred.


## Increment 852 — final legacy chart editor/command consumers retired

Migrated the automatic Region/Units/Sales Pivot chart consumer and all six seeded
chart edit/type-history cases. The exact LCG seeds and random draw order retain
original matrix sizes, orientations, values, type choices and presentation edits.
Current Bubble round trips retain an explicit layout:bubble source hint; assertions
account for only this field, require identical resolved data, and require six
undo steps to restore the exact original document. The Pivot case preserves the
full result reference and editor source options with exact insertion history.

Removed chart-editor-command-session.ts after its final callers migrated, all
chart-specific methods/descriptors/dispatch/guards from SheetObjectSessionFacet,
and its chart editor read-model derivation. Removed now-unused chart helpers,
imports and pivot-table-result-reference.ts. Generic sheet-object read/selection
and Pivot slicer/timeline functionality remain. Legacy chart read-model types
still serve compatibility typing and can be decoupled separately. The seeded
file retains its other workbook-level generator families. Exact pre-edit source
snapshots/hashes and mappings are in workbook-chart-consumer-retirement.json.

All 1,811 session tests / 339 files, 21 app chart DOM tests, root checks,
session/app builds and git diff --check pass. Evidence:
.tmp/consumer852-focused-final.log, .tmp/consumer852-session.log,
.tmp/consumer852-app.log, .tmp/consumer852-check-final.log and
.tmp/consumer852-build-final.log. The session suite preceded removal of proven
unused chart helpers/imports; final builds/app checks cover that cleanup. The
last unreferenced Pivot lookup file was removed after the builds; final root
checks pass afterward.

The non-test session import inventory now has 22 old-workbook files, down from
24 at checkpoint 841. Six legacy facets and final architecture/adapter review
remain open. Checkpoint 841 remains the latest broad workspace/browser run.
Performance optimization remains deferred.


## Increment 853 — full workspace and compiled-browser acceptance

All workspace builds/root checks and 11,641 tests / 1,689 files / 37 workspaces
pass, including 974 app tests / 145 files. All 193 compiled-browser cases /
12 groups / 3,005 assertions pass sequentially against the finished build without
retries. Evidence: workbook-acceptance-853.json, .tmp/full-workspace-853.log and
.tmp/release853-browser.log. The digest of 3,558 source/config/test files is
unchanged throughout verification.

This includes the Bubble explicit-Y editor/clear fixes, atomic chart configuration,
original chart fixture/seeded migrations, removal of the old chart command/editor
implementation and unreferenced Pivot lookup. The inventory records 22 non-test
session files importing the old workbook and six legacy facets. Final source
retirement, schema/adapter review and remaining architecture acceptance are open.
Bundle gzip exceeds the unchanged ceiling by 1,196 bytes (406 above checkpoint
841); all other bundle limits pass. The gap is recorded for later review in
workbook-deferred-performance.md. Performance optimization remains deferred.


## Increment 854 — current chart panel contract ownership

WorkbookChartPanelReadModel now derives its immutable type directly from the
current session projection. It no longer imports or extends the old sheet-object
chart editor read model. Removed all obsolete SpreadsheetChartEditor interfaces
and their package/app exports, the unused app ChartEditorModel interface and
unused legacy chart type imports. Active app command and selection contracts
remain. This is contract/source cleanup with unchanged product projection data.

Exact pre-edit sources/hashes and mapping are in
workbook-chart-panel-contract-retirement.json. The similarly named earlier
workbook-chart-contract-retirement.json (increment 736) remains untouched.

All 1,811 session tests / 339 files, 36 chart UI tests / 2 files, root checks,
session/app builds and git diff --check pass. Evidence:
.tmp/contract854-session.log, .tmp/contract854-app.log,
.tmp/contract854-check.log and .tmp/contract854-build-final.log. Source search
finds no remaining SpreadsheetChartEditor or unused ChartEditorModel references
in packages/apps. Six legacy facets and final architecture/adapter review remain
open. Checkpoint 853 remains the latest broad workspace/browser verification.
Performance optimization remains deferred.

### Increment 855 — clipboard API coverage and paste correctness

Migrates the final clipboard case from SpreadsheetSession.test.ts and five
integration cases to eight guarded current-session tests in
workbook-clipboard-api-retirement.test.ts. The exhausted legacy unit harness and
unused integration cell-value helper are removed. Original A/B text and selection,
retained clipboard, overlay dismissal, C/D text replacement, Fill tiling,
per-destination formula translation and rejected disjoint cuts remain covered,
with exact document undo/redo. Exact pre-edit sources and hashes are preserved in
workbook-clipboard-api-retirement.json.

The migration exposed two current product gaps: ordinary copy did not tile into
a multiple-sized selection, and successful copy paste retained its overlay.
Session now captures the submitted selection and prepares an atomic batch for
contiguous copy tiling. Cut, inserted-cell, whole-axis and nonmultiple selection
behavior remains single-destination. Successful copy dismisses its own overlay
while retaining the capture; a newer capture and navigation survive pending
completion. Unchanged paste dismisses the overlay without history. A protected
final tile rejects the full batch without workbook, history or selection changes.
Two earlier current-session tests now distinguish reusable capture from visible
overlay; context-menu clear still explicitly verifies overlay dismissal after a
fresh copy. An initial validation-based rejection fixture was unsuitable because
full paste replaces target validation; the protected-cell fixture verifies the
intended atomic failure contract.

Focused clipboard UI tests pass (15 tests / 4 files), root checks and app build
pass. Checkpoint 853 remains the latest broad workspace/browser verification.
Performance optimization remains deferred; batch-per-tile preparation and
allocation are recorded in workbook-deferred-performance.md without changing
budgets. Remaining legacy clipboard integration cases and six facets remain open.

Final validation: all 1,813 session tests / 339 files pass; session build and
`git diff --check` pass. Logs: .tmp/clipboard855-session-final.log,
.tmp/clipboard855-focused-final.log, .tmp/clipboard855-app.log,
.tmp/clipboard855-check.log, .tmp/clipboard855-build-final.log and
.tmp/clipboard855-session-build-final.log.

### Increment 856 — disjoint clipboard regions and inserted-cell references

Five guarded current-session tests replace five original integration cases in
workbook-clipboard-regions-retirement.test.ts. They retain the 10/formula/30
fixture, source red and destination blue gap borders, empty rejected disjoint
cut, original copied and cut insertion formulas, and relative/mixed/absolute
reference fixture. Exported captures contain exactly two single-cell regions and
no gap border. Destination gap formulas recalculate without replacement. Inserted
copies and cuts rewrite shifted/moved references, and all successful operations
have exact document undo/redo checks. Rejected cut/paste preserves workbook
identity, revision and cleared history, including empty undo/redo.

Current empty paste explicitly rejects with clipboardEmpty; legacy returned a
successful no-op. Both preserve all durable state. The original integration
borderStyle helper is now unused and removed; other legacy scenarios remain.
Exact pre-edit source, hash and mapping are preserved in
workbook-clipboard-regions-retirement.json. No product implementation or
performance budget changed in this increment.

All 1,813 session tests / 340 files pass, plus the final focused five-test run
which strengthens exported-region and border assertions. Root checks pass.
Logs: .tmp/regions856-session.log, .tmp/regions856-focused-final.log and
.tmp/regions856-check.log. Checkpoint 853 remains the latest broad verification;
remaining facets and final architecture/adapter review are still open.
Final session build and git diff --check pass. The initial build caught an
incorrect test-only export field access; the final test uses sheet.borderEdges
and verifies each exported region contains exactly one cell. Build evidence:
.tmp/regions856-build-final.log.

### Increment 857 — text clipboard, locale and expansion fixtures

Six guarded current-session tests in workbook-clipboard-text-retirement.test.ts
replace six original integration cases: displayed/quoted TSV with tabs and
newlines, clearing occupied destinations with blank pasted fields, outside-table
paste, the original two-by-two grid expansion, French decimal/boolean copy, and
out-of-bounds formula references. Successful mutations add exact document
undo/redo checks. Table coverage asserts the Products definition exists and is
preserved, with one paste history entry. Grid size is checked on the current
sheet rather than the legacy global engine configuration.

Current read models expose a formatted blank as input:"", value:null and its
format; the replacement explicitly checks retained bold formatting and sparse
unformatted blanks instead of the old undefined cell-data lookup. Tagged REF
errors replace legacy Error instances. The old private snapshot-history kind is
replaced by exact table/document history behavior. No product implementation or
performance budget changed. Exact original source and hash are archived in
workbook-clipboard-text-retirement.json. Fourteen cases remain in the legacy
integration file.

All 1,813 session tests / 341 files pass; the final focused six-test run additionally
verifies the table through the actual workbook.tables API (the initial type check
caught an incorrect sheet.tables test access). Root checks and git diff --check
pass. Evidence: .tmp/text857-session.log, .tmp/text857-focused-final.log and
.tmp/text857-check.log. Checkpoint 853 remains the latest broad verification.
Performance optimization and final architecture/adapter review remain deferred
and open, respectively.
Final session build passes: .tmp/text857-build-final.log.

### Increment 858 — frozen Paste Special values and destination format

Three guarded tests in workbook-paste-special-values-retirement.test.ts replace
three original legacy integration cases. The original 10 times two formula is
captured before its precedent changes to 25; the source recalculates to 50 while
the pasted value remains literal 20. The French 120000/1,3 fixture with #,##0.00
format retains its original expected literal input 92307,69 and numeric value
92307.69. The original B1 formula copied to C3 becomes =B3 while preserving the
destination's #00aa00 text color. Each operation adds one history entry and
restores exact documents and selection through undo/redo.

Exact pre-edit source/hash and mapping are preserved in
workbook-paste-special-values-retirement.json. The unused legacy iterateSelection
import is removed. Eleven conditional-format and validation cases remain in this
integration file. No product implementation, numeric behavior or performance
budget changed. The three focused tests pass; evidence is
.tmp/values858-focused.log. Checkpoint 853 remains the latest broad verification;
legacy facet cleanup and final architecture/adapter review remain open.
All 1,813 session tests / 342 files and root checks pass. The build also identified
the now-unused legacy unwrapCellValue import, which is removed. Evidence:
.tmp/values858-session.log and .tmp/values858-check.log.
Final session build and git diff --check pass; .tmp/values858-build-final.log.

### Increment 859 — conditional-format clipboard coverage

Two guarded current-session tests in workbook-clipboard-conditional-retirement.test.ts
replace the remaining conditional-format clipboard integration cases. The original
1/2 source and 2/0 destination retain all three rules: formula condition,
formula-valued cell operand, and both icon-set thresholds (including the percent
threshold's exclusive flag). Captured rule count, translated formulas, source
formula retention, destination coverage and effective colors are explicit.
Undo restores all four original rules and the destination's green color; redo
restores the exact post-paste document. Formats-only paste preserves cell input.

The original 9/9 cut moves A1 to C1 while B1 remains formatted. Current storage
coalesces adjacent coverage into B1:C1 instead of the old C1 then B1 list; the
assertions verify that exact normalized range, no A1 formatting, both B1/C1
formats, consumed cut clipboard and exact document undo/redo. This is equivalent
coverage rather than a behavior relaxation.

Exact original source/hash and mapping are in
workbook-clipboard-conditional-retirement.json. The exhausted old-engine
effectiveCell helper and conditional-format import are removed; nine validation
cases remain in the legacy integration file. Both focused tests pass. No product
implementation or performance budget changed; performance optimization remains
deferred. Checkpoint 853 remains the latest broad verification and the remaining
legacy facets and final architecture/adapter audit remain open.
All 1,813 session tests / 343 files and root checks pass. Initial build identified
the fixture threshold array needed a readonly two-element tuple; the fixture now
uses `as const`, with no runtime change. Logs: .tmp/conditional859-focused-final.log,
.tmp/conditional859-session.log and .tmp/conditional859-check.log.
Final session build and git diff --check pass; .tmp/conditional859-build-final.log.

### Increment 860 — validation clipboard formula references

Four guarded current-session cases in
workbook-clipboard-validation-reference-retirement.test.ts replace the original
clipped-list replacement, clipped formula copy/external-reference cut,
inside-cut operand and outside-cut dependent operand tests. All original fixtures
remain: Allowed versus Other, 3/4 equality inputs, E1 copied reference, B1 external
cut reference and E1/D1 moved references with their exact formula anchors.

Captured list rules are explicitly clipped. Full copy replaces destination
validation before writing Allowed and retains source A2 coverage. Formula-only
validation transfer accepts 4 and rejects 3 at D1; an external dependent rule
rejects 2 after B1 moves to D1. Rejected edits preserve workbook identity and
history. Each successful clipboard operation now checks a single history entry
and exact whole-document undo/redo, including both stages of the clipped-copy
then cut scenario.

Exact original source/hash and mapping are in
workbook-clipboard-validation-reference-retirement.json. No product implementation
or performance budget changed. Earlier remaining-case counts counted plain it
calls only: the legacy file additionally contains a two-mode it.each overlap case.
After this increment it contains five plain cases plus two overlap variants,
seven runnable tests in total. The four focused replacements pass;
.tmp/validation860-focused.log. Broader facet cleanup and final architecture/
adapter review remain open; checkpoint 853 remains the latest broad verification.
All 1,813 session tests / 344 files, session build, root checks and git diff --check
pass. Evidence: .tmp/validation860-session.log, .tmp/validation860-build.log and
.tmp/validation860-check.log.

### Increment 861 — retire the exhausted legacy integration harness

Seven guarded current-session tests in
workbook-clipboard-validation-transfer-retirement.test.ts preserve the remaining
five plain tests and two overlap variants from SpreadsheetSession.integration.test.ts.
The old file is now fully exhausted and removed. Exact source/hash and mappings
are archived in workbook-clipboard-validation-transfer-retirement.json.

Retained fixtures cover Allowed/Keep validation-only transfer, formats preserving
target validation, values-only rejection, Free replacing Restricted including
removal of the target rule, Open/Closed absolute F1:F2 source across C3:D4,
nonblank Allowed cut, and overlapping One/Two cut in both reject and warn modes.
Successful transfers restore exact full documents through one-step undo/redo.
The negative translated formula case preserves the original green/red borders,
conditional formatting and validation fixture; rejection preserves workbook
identity/revision, document, history, selection and captured clipboard. A session
subscriber verifies no workbook publication while allowing legitimate validation
feedback publication. Overlap tests explicitly assert no validation feedback.

All seven focused replacements pass (.tmp/transfer861-focused.log). No product
implementation or performance budget changed. Performance optimization remains
deferred. Other clipboard/facet tests and source APIs remain, so this retirement
does not establish full legacy cleanup. Checkpoint 853 remains the latest broad
workspace/browser verification; final architecture/adapter review remains open.
All 1,813 session tests / 344 files, session build, root checks and git diff --check
pass. Logs: .tmp/transfer861-session.log, .tmp/transfer861-build.log and
.tmp/transfer861-check.log.

### Increment 862 — subscriber and error-reporter failure isolation

Three guarded current-session variants in
workbook-clipboard-subscriber-retirement.test.ts replace the two reporter variants
from subscriber-reporting.test.ts and the session-subscriber cut case from
cut-paste-atomic-preconditions.test.ts. The exhausted reporter file is removed;
the separate workbook-subscriber case remains for its own migration. Original
sources and hashes are archived in workbook-clipboard-subscriber-retirement.json.

All variants retain source A1 to C3, a throwing subscriber, later subscriber,
matching report/delivery counts, finalized cut clipboard/overlay and history,
undo restoration, and no console fallback even if host console logging throws.
Current factory reporting is an explicit required host callback: the old omitted
reporter maps to a silent callback, alongside throwing and recording callbacks.
Exact full document undo/redo and both history depths are checked; listeners,
sessions and the console spy are cleaned up. All three focused cases pass
(.tmp/subscriber862-focused.log). No product implementation or performance-budget
change was needed. Remaining legacy clipboard tests/source and final architecture/
adapter review are still open; checkpoint 853 is the latest broad verification.
Increment 862 final validation completed before interruption: all 1,813 session
tests / 344 files, session build, root checks and git diff --check passed. Logs:
.tmp/subscriber862-session.log, .tmp/subscriber862-build.log and
.tmp/subscriber862-check.log.

### Increment 863 — stale cut and exact rich self-cut preconditions

Two guarded tests in workbook-clipboard-preconditions-retirement.test.ts replace
the original old/new stale-cut fixture and kept self-cut with its #123456 border,
#abcdef conditional format and list validation. Rejected stale cut preserves
newer source data, workbook identity/revision, history, selection and clipboard.
Exact self-cut consumes its clipboard with an unchanged outcome, no document or
history mutation, and no workbook publication. Current staleCutSource replaces
the old staleSource rejection code. Exact pre-edit source/hash is archived in
workbook-clipboard-preconditions-retirement.json; the unused border-key import
is removed from the remaining legacy test file.

A proposed rich-import replacement exposed a contract difference before retirement:
the old fixture authors iconSet directly in cell formatting, whereas current
EditableCellFormat forbids derived conditional-format presentation fields. The
legacy rich-import case remains intact, with no weakened assertion accepted.
The exploratory replacement is outside the test suite at
.tmp/preconditions863-rich-pending.txt; resolve the intended imported/presentation
behavior before retiring that case. Malformed/foreign transfer and workbook-level
subscriber cases also remain. No product implementation or performance budget
changed. Checkpoint 853 remains the latest broad verification; full legacy cleanup
and final architecture/adapter review remain open.
Validation: session build, root checks and git diff --check pass. The full session
run passed 1,809 tests / 343 files but exited 1 after two fork workers failed to
start (sheet-default-name and workbook-table-cut-paste). After that process was
confirmed terminal, those exact two files passed all four tests with maxWorkers=1.
Combined coverage is 1,813 tests / 345 files; this is not a clean single full-run
result. Logs: .tmp/preconditions863-session.log,
.tmp/preconditions863-worker-retry.log, .tmp/preconditions863-build.log and
.tmp/preconditions863-check.log. No test timeout or product budget was relaxed.

### Increment 864 — resolve rich-import authored versus derived formatting

The pending increment 863 fixture is resolved against the existing target contract:
model/authored-cell-format.ts explicitly omits dataBar/iconSet, document decoding
uses the same validation, and workbook-runtime-rewrite.md requires rejection of
derived cell formats. This also matches earlier clear-bundle and move-policy
migrations. The original 3Arrows/index2/showValuefalse object is now explicitly
asserted rejected through both cells.format and clipboard-document import, with
unchanged workbook/history or exact session snapshot. It is not silently dropped.

workbook-clipboard-rich-import-retirement.test.ts preserves the original source
text, centered bold authored format, B2:C3 hyperlink, Ada Review note, full
person/comment/mention metadata and timestamp. Current copy semantics regenerate
comment/mention IDs; the shared assertion checks canonical fresh identities,
semantic equality, relationships and retained source identities. Caller mutation
of the exported note after submission cannot change the imported capture. Exact
whole-document undo/redo is added. No product contract or implementation changed.

The original legacy rich-import case and its now-unused payload-validator import
are removed. Exact source/hash and mapping are archived in
workbook-clipboard-rich-import-retirement.json. The question recorded in increment
863 is closed; malformed/foreign transfer and workbook-subscriber legacy cases
remain. Focused replacement passed (.tmp/rich864-focused.log). Performance work
remains deferred and checkpoint 853 remains the latest broad verification.
All 1,813 session tests / 346 files pass in a clean full run, as do session build,
root checks and git diff --check. Logs: .tmp/rich864-session.log,
.tmp/rich864-build.log and .tmp/rich864-check.log.

### Increment 865 — malformed clipboard document rejection

All 38 malformed-input categories from the legacy atomic-precondition table are
retained in workbook-clipboard-malformed-retirement.test.ts with throwing legacy
module guards. Original invalid values cover envelopes, bounds, cell coordinates,
input, formats, hyperlinks, notes, comment persons/timestamps/status/mentions,
non-finite values, materialized sources, unexpected fields, provenance, conditional
format ranges/formulas/operands/icon thresholds, validation formulas/lists,
borders, rule footprints and column widths. Every rejection preserves exact
session snapshot identity, full document and zero subscriber notifications.

The current byte-neutral transfer schema uses region arrays, sheet metadata,
coordinate/data cells, literal content and a separate copy-time values array.
Original corruptions are mapped to those corresponding fields; mode and cutSource
are now explicitly forbidden portable-envelope fields. Derived dataBar/iconSet
remain forbidden authored formats. No malformed category is dropped. The original
comment IDs/time/text and malformed nested values are retained.

Exact source/hash and mapping are in workbook-clipboard-malformed-retirement.json.
The legacy table and unused validCommentThread/withClipboardCell helpers are
removed. Foreign cut and workbook-subscriber cases remain. All 38 focused tests
pass (.tmp/malformed865-focused.log). No product implementation or performance
budget changed; full cleanup and final architecture/adapter review remain open.
All 1,813 session tests / 347 files, session build, root checks and git diff --check
pass. Logs: .tmp/malformed865-session.log, .tmp/malformed865-build.log and
.tmp/malformed865-check.log. Checkpoint 853 remains the latest broad verification.

### Increment 866 — retire clipboard atomic-precondition harness

Four guarded tests in workbook-clipboard-authority-retirement.test.ts replace the
three remaining foreign-cut variants and workbook-subscriber failure case. The
exhausted cut-paste-atomic-preconditions.test.ts is removed. Exact original source,
hash and mapping are in workbook-clipboard-authority-retirement.json.

Original from-source and valuable-target fixtures remain for foreign, structured
clone and missing-provenance inputs. Current portable input accepts only detached
range documents, so cut envelopes are rejected with exact source/target snapshot
preservation. A subsequent valid content import verifies the intended copy path:
the source workbook, cut clipboard and all source session state remain untouched,
and target undo/redo restores exact documents. This does not introduce portable
source-deletion authority.

A test-only wrapper around the real runtime factory installs two real workbook
subscribers before session subscriptions. One throws; the later listener, session
clipboard completion and history still finalize. Original source A1 to C3 and
one-call listener/reporter assertions remain, extended to exact document undo/redo
and matching subsequent report counts. Production runtime authority remains
private; no new product API or implementation change is introduced.

All four focused cases pass (.tmp/authority866-focused.log). Performance work
remains deferred. Other clipboard/facet legacy sources and final architecture/
adapter review remain open; checkpoint 853 is still the latest broad verification.
All 1,813 session tests / 347 files, session build, root checks and git diff --check
pass. Logs: .tmp/authority866-session.log, .tmp/authority866-build.log and
.tmp/authority866-check.log.

### Increment 867 — inserted rich cell contents across shifts and sheets

Two guarded current-session tests in
workbook-clipboard-insert-rich-retirement.test.ts retain the original source/target
and cut-source/right-target fixtures, coordinates, colors, bold format, external
links, Ada notes, full original comment identity/time/text, validation and
conditional-format rules, top borders and dependent formulas. Copying down shifts
both existing bundles, gives copied comments fresh canonical identities and
preserves shifted identities. Cross-sheet cut shifts right, preserves moved
comment identity and removes source content, validation, conditional formatting
and borders. Effective conditional colors and consumed cut state are also checked.
Both operations create one history entry with exact document undo/redo.

The two legacy cases, unused THREAD/RichCellSpec/addRichCell/expectRichCell helpers
and associated imports are removed; four remaining insert-bundle cases stay.
Exact original source/hash and mapping are archived in
workbook-clipboard-insert-rich-retirement.json. Current explicit literal-list
source replaces the legacy values shorthand; history behavior is checked rather
than its old private snapshot discriminator. Both focused tests pass
(.tmp/insert867-focused.log). No product implementation or performance budget
changed; remaining cleanup and final architecture/adapter review remain open.
All 1,813 session tests / 348 files, session build, root checks and git diff --check
pass. Logs: .tmp/insert867-session.log, .tmp/insert867-build.log and
.tmp/insert867-check.log. Checkpoint 853 remains the latest broad verification.

### Increment 868 — retire remaining insertion formula bundle harness

Four guarded current-session cases in
workbook-clipboard-insert-formula-retirement.test.ts preserve the remaining
clipboard-insert-bundle.test.ts scenarios. The exhausted legacy file and helpers
are removed; exact source/hash and mapping are in
workbook-clipboard-insert-formula-retirement.json.

Original formulas and coordinates are retained: surviving E5 anchor after A1
moves across sheets, Sheet2 B2-to-B3 insertion before a cut, moved B1 and outside
Sheet2 references in cell/validation/conditional formulas, and copy translation
producing target C3 while source rules track B3. Bold/italic/underline rule roles,
remaining multi-range identity and formula anchors are asserted. AND is supported
through explicit logical function-pack registration. All successful cases verify
one history entry and exact document undo/redo. The original Blocked/Allowed
fixture rejects and preserves workbook identity, history, clipboard and selection,
proving the structural shift does not leak through a failed paste.

All four focused cases pass (.tmp/formula868-focused.log). No product implementation
or performance budget changed. Other clipboard/facet legacy work and final
architecture/adapter review remain open; checkpoint 853 remains the latest broad
workspace/browser verification.
All 1,813 session tests / 348 files, session build, root checks and git diff --check
pass. Logs: .tmp/formula868-session.log, .tmp/formula868-build.log and
.tmp/formula868-check.log.


## Increment 869 — full workspace and compiled-browser acceptance

Full npm test passes all builds/root checks and 11,643 tests / 1,698 files across
37 workspaces, including 974 app tests / 145 files. All 193 compiled-browser cases
in 12 sequential groups pass with 3,005 assertions and no retries, using the final
build. Source/config/test digest covers 3,567 files and is unchanged throughout.
Evidence: workbook-acceptance-869.json, .tmp/full-workspace-869.log and
.tmp/release869-browser.log. This checkpoint covers the clipboard correctness
fixes and original-fixture migrations through 868. Previous worker-start failures
in increment 863 do not recur in this clean full run.

The inventory still finds six legacy facets and 22 non-test session files importing
the old workbook. Test-harness retirement does not establish implementation
retirement; source cleanup and final schema/adapter/architecture review remain
open. Bundle measurement is 4,297,821 raw / 1,109,312 gzip bytes, 1,362 above the
unchanged gzip ceiling (166 above checkpoint 853); other limits pass. The gap is
recorded for later performance review, with no budget relaxation or optimization.

## Increment 870 — paste-special session harness retirement

Replaced all nine scenarios in the old paste-special-session.test.ts with guarded
current-runtime tests in workbook-paste-special-session-retirement.test.ts, then
removed the exhausted legacy suite and its engine/persistence harness. Exact old
source, SHA-256 and mapping are preserved in
workbook-paste-special-session-retirement.json. Original coordinates, values,
formulas, border/colors, blank targets and validation conditions are retained.
Current rangeSummary supplies the source/target labels; current document JSON
serialization and loadWorkbookSession replace the old engine persistence adapter.
Every successful mutation additionally verifies a single history entry and exact
document/selection undo/redo; the persistence case verifies the entire restored
document and original transposed 4/5 values.

All nine focused cases and all 1,813 session tests / 348 files pass. Session build,
root checks and git diff --check pass. Evidence: .tmp/special870-focused.log,
.tmp/special870-session.log, .tmp/special870-build.log and
.tmp/special870-check.log. No product implementation or performance budget changed.
Checkpoint 869 remains the latest broad workspace/browser verification. Remaining
clipboard implementation retirement and final architecture/adapter review stay open.

## Increment 871 — unused clipboard presentation and dispatch API retirement

Removed 184 lines from clipboard-session.ts: the unused legacy paste-special
dialog derivation, option/dialog interfaces, command union and dispatcher, MIME
getter, label helper, API signatures and their imports. Removed the corresponding
four public type exports. Repository source searches found no consumers; the
only internal dialog caller was the deleted unused dispatcher. Current product
read models and WorkbookSession command dispatch remain unchanged. Direct legacy
clipboard methods still needed by remaining invariant suites are retained.

Pre-edit sources and SHA-256 records are in
workbook-clipboard-dialog-api-retirement.json. All 1,813 session tests / 348 files,
session and app builds, root checks and git diff --check pass. Logs:
.tmp/dialog871-session.log, .tmp/dialog871-build.log,
.tmp/dialog871-app-build.log and .tmp/dialog871-check.log. Existing current-runtime
read-model, external clipboard and guarded original-fixture tests cover the
replacement APIs. No performance optimization or budget adjustment was made;
the app build's large-chunk warning remains part of the deferred performance work.
Checkpoint 869 is still the latest broad workspace/browser verification. Remaining
legacy source retirement and architecture/adapter acceptance remain open.

## Increment 872 — clipboard helper harness retirement

Replaced the seven original clipboard.test.ts cases with guarded current-runtime
coverage in workbook-clipboard-helpers-retirement.test.ts and removed the exhausted
legacy suite. Original TSV strings and blank/text/boolean/12.5 values are retained.
Rich ownership tests retain bold, #112233 dashed width-2 border, italic conditional
format, A/B list validation and 120/144 column widths. Mutating exported JSON
clones cannot change the retained capture. Missing source names and portable
runtime provenance reject without changing session state. Merged-source copy/cut
and stale-cut-after-merge preserve the complete session snapshot on rejection.

The mapping in workbook-clipboard-helpers-retirement.json archives original source
and SHA-256 and records representation differences: sheet.name, forbidden portable
provenance, omitted default widths, structural merge overlay dismissal and explicit
staleCutSource rejection instead of a success/no-op. Current clipboard exports
omit merge stores, matching the original capture expectation. No product code or
performance budget changed. Remaining clipboard helpers still have legacy callers
and are retained for their eventual migration. Checkpoint 869 remains the latest
full workspace/browser checkpoint; source retirement and final architecture/adapter
review remain open.

All seven focused tests and all 1,813 session tests / 348 files pass. Session build,
root checks and git diff --check pass. Logs: .tmp/helpers872-focused.log,
.tmp/helpers872-session.log, .tmp/helpers872-build.log and .tmp/helpers872-check.log.

## Increment 873 — text-paste interpretation and scheduled atomicity

Four original text-paste.test.ts scenarios now run against the current session in
workbook-text-paste-preparation-retirement.test.ts with guards rejecting legacy
workbook/session imports. Original hello/25%/TRUE/SUM/multiline/date fields and
North/percent/blank repetition are retained. Tests assert interpreted values and
transport fields instead of retired worker dictionary/kind-array representations.
The latter are performance/implementation details, not a required product format.

Original A/B/C and A/B first rows are retained in scheduled runtime tests, with
399 extra numeric rows crossing the real preparation threshold. While paused,
workbook identity, empty history and absence of workbook publication are checked.
After release all 400 rows are verified, only one workbook version is published,
and exact document undo/redo is checked. Navigation to F6 retains its location
while the submitted A/B target remains A1:B1. Old fixed chunk-yield counts and
cellRange history tags are replaced with externally observable guarantees.

Original source and SHA-256/mapping are archived in
workbook-text-paste-preparation-retirement.json. The final legacy case, cancellation
on active-sheet change, remains in text-paste.test.ts: current captured-target
submission semantics must be reconciled explicitly before retiring it. This is
an open behavior review, not silently replaced coverage. No product code or
performance budget changed. Broad checkpoint 869 remains historical acceptance;
remaining legacy and final architecture/adapter work stays open.

All four focused cases and all 1,813 session tests / 349 files pass. Session build,
root checks and git diff --check pass. Logs: .tmp/text873-focused.log,
.tmp/text873-session.log, .tmp/text873-build.log and .tmp/text873-check.log.

## Increment 874 — text-paste navigation contract and legacy async path removal

Resolved increment 873's open sheet-change case using the replacement command
contract documented in workbook-runtime-rewrite.md, Replacement text paste command:
target sheet/coordinate are captured at submission; later navigation supersedes
completion selection, not the submitted mutation. The current runtime intentionally
does not implicitly cancel a paste when switching sheets. Explicit cancellation
must still leave both sheets/history untouched and prevent late publication.

Two guarded tests in workbook-text-paste-navigation-retirement.test.ts pause real
runtime preparation after the original A fixture plus 399 numeric rows. Navigation
alone commits exclusively to the original sheet, preserves Other!B2 navigation,
verifies every row and exact undo/redo, and leaves the other sheet's entire cell
store unchanged. Explicit cancelPendingCommands rejects with canceled, retains
workbook identity and empty history, and publishes nothing after scheduler release.
This is an explicit migration of the old implicit-cancel contract, not equivalent
return-value behavior. The open question in increment 873 is closed.

Removed the final text-paste.test.ts and unused legacy pasteTextAsync,
pastePreparedTextAsync, task-commit branch, async result/executor/scheduler types,
synchronous executor/scheduler defaults, session options/private/context wiring
and public exports. Synchronous legacy text parsing remains for existing callers.
Original source/digests and mapping are in workbook-text-paste-async-retirement.json.
A scripted object-property deletion initially left stray commas; compilation
caught them, they were corrected, and final verification was restarted after the
initial commands terminated. No current product behavior or performance budget
changed. Full architecture/adapter review and remaining source retirement stay open.

Final verification passes all 1,814 session tests / 349 files, session/app builds,
root checks and git diff --check. Logs: .tmp/nav874-session-final.log,
.tmp/nav874-build-final.log, .tmp/nav874-app-build-final.log and
.tmp/nav874-check-final.log. The latest broad workspace/browser checkpoint remains
869; the existing app large-chunk warning remains deferred performance work.

## Increment 875 — unused synchronous text-paste source retirement

Repository-wide source search confirms no remaining callers of the legacy
clipboard.pasteText entry point. Removed its facet API/method, prepared-text
planning/commit functions, the entire 135-line text-paste.ts parser/classifier,
and public parser/type exports. Removing that sole caller also removes the
withCellRangeHistoryResult context wiring, legacy SpreadsheetSession wrapper and
history helper. Total net removal: 310 lines across six files. Remaining history
representation and other clipboard methods still require separate retirement.

Exact pre-edit sources/digests and rationale are preserved in
workbook-text-paste-sync-retirement.json. Current WorkbookSession text parsing,
cooperative scheduling, cancellation and publication are unchanged; original
fixtures are covered by increments 857, 873 and 874 plus existing current-runtime
suites. The initial scripted removal left an extra import comma, detected by
compilation; it was fixed and validation restarted after the initial runs ended.
No performance optimization or budget adjustment was made. The broad acceptance
checkpoint remains 869; remaining source and architecture/adapter gates are open.

Final verification passes all 1,814 session tests / 349 files, session/app builds,
root checks and git diff --check. Logs: .tmp/sync875-session-final.log,
.tmp/sync875-build-final.log, .tmp/sync875-app-build-final.log and
.tmp/sync875-check-final.log. The app's large-chunk warning remains deferred.

## Increment 876 — exhausted session range-history representation

The synchronous text-paste removal eliminated the last producer of session
cellRange history entries. Source search across packages/apps confirms no remaining
construction or consumers beyond the legacy type/restore branch. Removed
CellRangeHistoryEntry, the union branch, SelectionRange import and lazy checkpoint
capture/restore branch in SpreadsheetSession. The remaining async moved-head
fallback retains explicit moved-head checkpoint, latest undo.after, then latest
redo.before precedence using the sole remaining snapshot entry representation.
Current WorkbookHistoryTimeline and runtime history are unchanged.

Original sources and digests are archived in
workbook-session-range-history-retirement.json. Legacy workbook sparse-checkpoint
APIs and their invariant tests remain for separate source retirement; this change
does not claim those removed. Current source inventory finds 21 non-test session
files directly importing @msheet/workbook, down from checkpoint 869's 22 following
the text-paste.ts removal. Six legacy facets remain. No performance optimization
or budget adjustment occurred; final source/architecture/adapter gates stay open.

All 1,814 session tests / 349 files, session build, root checks and git diff --check
pass. Logs: .tmp/history876-session.log, .tmp/history876-build.log and
.tmp/history876-check.log. Checkpoint 869 remains the latest broad verification.

## Increment 877 — overwritten destination reference owners

Moved three parameterized groups (12 original cases) from
cut-paste-reference-graph-partial-owner-guards.test.ts into guarded current-runtime
workbook-cut-overwritten-owner-retirement.test.ts. Original Inputs/Report sheets,
10/20/30/40 source values, A1:B2 source, D4:E5 target, B1 overlap and SUM(A1:C2)
references are retained. Fully overwritten destination formula/CF/validation
owners allow same- and cross-sheet moves; surviving multi-range, partially covered
and source-overlapping CF/validation owners still reject atomically.

The current validation command requires the original first-range formula anchor
explicitly; the test fixture now supplies it. Rejections additionally verify exact
rule identity, current invalidRangeMove code, unchanged whole session snapshot,
no workbook publication and retained cut clipboard. Successes verify one history
entry and exact document undo/redo. All twelve focused cases pass; original source,
digest and mapping are in workbook-cut-overwritten-owner-retirement.json.
The twelve other partial-owner fixture families and partial table/range-filter
cases remain in the legacy file. No product or performance budget changed.

All 1,814 session tests / 350 files, session build, root checks and git diff --check
pass. Logs: .tmp/owner877-focused-final.log, .tmp/owner877-session.log,
.tmp/owner877-build.log and .tmp/owner877-check.log. Broad checkpoint 869 remains
latest full workspace/browser evidence; remaining source/architecture/adapter
gates remain open.

## Increment 878 — external partial-reference owners

Migrated eight fixture families (16 same/cross-sheet cases) from the remaining
partial-owner guard suite to guarded current-runtime tests in
workbook-cut-partial-reference-retirement.test.ts. Retains original Inputs/Report
names, 10/20/30/40 source, A1:B2 to D4:E5 move, A1:C2 partial reference, H3 owners,
Jump hyperlink, PartialBlock and PartialFormula with I9 base, SUM expressions,
repeated-qualified reference and bold conditional format. Current name.setFormula
replaces old document injection; custom validation supplies its H3 anchor explicitly.

Each move must reject with invalidRangeMove, leave the exact session snapshot and
whole document unchanged, publish no workbook change, retain the cut clipboard
and original source, and leave the target empty. Original source/digest and
code/schema mapping are preserved in workbook-cut-partial-reference-retirement.json.
All sixteen focused cases pass. Four fixture families (table calculated column,
custom total, Pivot source and chart source) and partial table/range-filter coverage
remain in the legacy suite. No product code or performance budget changed.

All 1,814 session tests / 351 files, session build, root checks and git diff --check
pass. Logs: .tmp/partial878-focused.log, .tmp/partial878-session.log,
.tmp/partial878-build.log and .tmp/partial878-check.log. Full workspace/browser
checkpoint 869 remains the latest broad evidence; source retirement and final
architecture/adapter verification remain open.

## Increment 879 — final partial table/Pivot/chart/filter guard migration

Replaced the remaining 12 same/cross-sheet cases from
cut-paste-reference-graph-partial-owner-guards.test.ts with guarded current-runtime
workbook-cut-partial-object-retirement.test.ts, then removed the exhausted old
suite and its atomic-guard helper. Original Inputs/Report, cell values, labels,
SUM(A1:C2), table geometry, G7 chart anchor, detached partial-source Pivot identity,
PartiallyCutTable and equals-30 criteria remain. The custom total retains the
original hidden {function: sum, customFormula} metadata through document loading;
a detached Pivot source is likewise loaded without inventing a report. The current
range-filter representation uses its default-id entry.

All 12 focused cases reject with invalidRangeMove and retain exact session snapshot
identity, no workbook publication, source values, empty destination and cut
clipboard. Original source/digest and mapping are preserved in
workbook-cut-partial-object-retirement.json. Shared legacy reference harness still
has other callers and remains. No product code or performance budgets changed;
remaining source/architecture/adapter work is still open.

All 1,814 session tests / 351 files, session build, root checks and git diff --check
pass. Logs: .tmp/object879-focused.log, .tmp/object879-session.log,
.tmp/object879-build.log and .tmp/object879-check.log. Checkpoint 869 remains the
latest broad workspace/browser verification.

## Increment 880 — rule references, scoped names and move history

Migrated all 17 cases from cut-paste-reference-graph-rules-history.test.ts into
guarded current-runtime workbook-cut-rule-history-retirement.test.ts, then removed
the exhausted legacy suite. Original case-insensitive Inputs qualifiers, Input Data
LocalRate, global Rate=7 versus local Rate=99, dependent SUM/list rules, H3/I3 owners,
A1:B2 to D4:E5 move, colors and name anchors are retained. Every successful move
checks one history entry and exact full-document undo/redo with revision increments;
publication fixtures check only one new workbook version.

The original global-name-shadow guard is explicitly superseded by the current
move-formula-name-scope implementation and its existing named-binding tests:
[0]!Rate preserves the workbook binding even with a destination local Rate. The
three migrated cases verify exact qualification in cell/CF/DV, original values,
single publication and exact history instead of expecting legacy nameScopeConflict.
This is an existing current-runtime capability, not a new behavior change. Explicit
validation anchors and awaited clearHistory adapt original fixtures to current APIs.

Original source, SHA-256 and mapping are in workbook-cut-rule-history-retirement.json.
All 17 focused cases pass. Shared legacy reference harness remains used by
cut-paste-reference-graph-owners.test.ts. No performance optimization or budget
change occurred; remaining source and architecture/adapter reviews remain open.

All 1,814 session tests / 351 files, session build, root checks and git diff --check
pass. Logs: .tmp/rules880-focused-final.log, .tmp/rules880-session.log,
.tmp/rules880-build.log and .tmp/rules880-check.log. Checkpoint 869 remains the
latest broad workspace/browser verification.

## Increment 881 — final reference-owner suite and shared harness retirement

Migrated all 16 original same/cross-sheet cases from
cut-paste-reference-graph-owners.test.ts into guarded current-runtime
workbook-cut-reference-owner-retirement.test.ts. Preserves mixed-case qualified
and moved/dependent formulas, Jump hyperlink, MovedBlock name, MoveDependents table
formula, MoveTotals visible custom total, detached Pivot source ids and every
Bubble direct reference: main/category, X/Y/size/name, chart title and all four
axis titles. Original source/target geometry, labels, values and chart anchor remain.
Every move checks cleared source, one history entry and exact document undo/redo.
Dependent arithmetic additionally checks the resulting value 20.

The strict current loader rejected an initially inconsistent total fixture. The
current authoring command now populates its formula cell before loading the
original sum/customFormula metadata, retaining original durable intent while
respecting document consistency. All sixteen focused cases pass.

Removed the exhausted legacy suite and helpers/cut-paste-reference-graph-invariants.ts
after source search confirmed no other callers. Original source/digests and mapping
are in workbook-cut-reference-owner-retirement.json. No current product or
performance budget changes; remaining source and architecture/adapter gates stay open.

All 1,814 session tests / 351 files, session build, root checks and git diff --check
pass. Logs: .tmp/reference881-focused-final.log, .tmp/reference881-session.log,
.tmp/reference881-build.log and .tmp/reference881-check.log. Checkpoint 869 remains
latest broad workspace/browser verification.

## Increment 882 — insert-copy validation and metadata shift

Migrated five original cases from three groups in insert-copy-cells-invariants.test.ts
to guarded current-runtime workbook-insert-copy-validation-retirement.test.ts.
Original Warned/Allowed copy warning retains reusable clipboard and dismisses its
overlay. Original plain-copy/rich-target insertion at D4 shifts bold contains-rich
conditional formatting and warning validation to D5 or E4, retaining rule identity
and leaving the new target unvalidated. Original Blocked/Allowed down/right
insertions reject, retaining exact workbook, clipboard, visible overlay, selection,
history and source/target values while reporting the intended validation error.
Failure checks full snapshot equality except feedback and no workbook publication.
Successful cases add exact document undo/redo and one history entry.

All five focused cases pass. Original source/digest and mapping are recorded in
workbook-insert-copy-validation-retirement.json. Other insert-copy fixtures and
helpers remain for migration. No product or performance-budget change occurred;
remaining cleanup and final architecture/adapter reviews stay open.

All 1,814 session tests / 352 files, session build, root checks and git diff --check
pass. Logs: .tmp/validation882-focused.log, .tmp/validation882-session.log,
.tmp/validation882-build.log and .tmp/validation882-check.log. Checkpoint 869 remains
the latest broad workspace/browser verification.

## Increment 883 — insert-copy origin rename and overlapping source

Migrated three cases from two original insert-copy groups into guarded
workbook-insert-copy-origin-retirement.test.ts. Copy Origin is captured at A1:B1,
then renamed Renamed Origin before E5 insertion. Exact source E6/copied I10
formulas, 10/lane peer shifted contents, custom/numeric validation anchors and
bold conditional formula are retained. Exported capture still has the original
sheet name and content; its current identity remains reusable.

Down/right fixtures retain original C6/F3 source, C3 insertion, C7/G3 shifted
source, overlapping-copy text, bold format and Ada note. Both source and copy are
verified, old source clears, and each case adds one history entry with exact
document undo/redo and retained clipboard. Original source/digest/mapping are in
workbook-insert-copy-origin-retirement.json. All three focused cases pass.
Other insert-copy cases/helpers remain; no product or performance changes.

All 1,814 session tests / 353 files, session build, root checks and git diff --check
pass. Logs: .tmp/origin883-focused.log, .tmp/origin883-session.log,
.tmp/origin883-build.log and .tmp/origin883-check.log. Broad checkpoint 869 remains
latest full workspace/browser evidence; final source/architecture/adapter gates
remain open.
