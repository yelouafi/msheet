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

### Increment 884 — inserted-copy conditional-format order

Migrated the original overlapping-rule case to the current session API in
workbook-insert-copy-rule-order-retirement.test.ts. It retains Match at A1,
cross-sheet E5 insertion down, blue italic lower rule and red bold top rule with
stop-if-true. Current creation explicitly uses position:first to preserve the
legacy prepend behavior. Assertions cover exact priority/order/stop flags,
fresh copied IDs, effective red bold without italic, unchanged source rules,
retained clipboard, one history entry and exact document undo/redo.

The original case and now-unused effective-format import were removed only
after its replacement passed. Exact pre-edit source, digest and mapping are in
workbook-insert-copy-rule-order-retirement.json. Foreign identity and participant
collision cases remain: they inject private legacy clipboard state, whereas the
current external-document paste retains a paste-special source. Their insertion
semantics require a faithful current-boundary mapping before retirement; an
ordinary paste is not equivalent evidence. No product or performance changes.

All 1,814 session tests / 354 files, session build, root checks and git diff --check
pass. Logs: .tmp/rule884-focused.log, .tmp/rule884-session.log,
.tmp/rule884-build.log and .tmp/rule884-check.log. Broad checkpoint 869 remains
the latest full workspace/browser evidence; final source, architecture and
adapter gates remain open. Performance review stays deferred in
workbook-deferred-performance.md with existing budgets unchanged.

### Increment 885 — foreign inserted-copy identity collisions

Resolved the boundary question from increment 884 through the public current
session.execute range.paste command with targetPlacement insertCells/down.
This performs the original insertion, not an ordinary paste. A foreign runtime
capture retains provenance; an exported/imported document provides the detached
variant. No new product API or private state injection is needed.

Four current-session cases preserve the original Shared Origin/Local Alias
sheet-1 collision, E5 insertion, foreign I9 formula and shifted E6 LANE. The
participant cases retain original UUIDs, metadata, timestamps, mention, reply
and identical/conflicting resident definitions. They verify participant reuse
or rebasing, parent/mention consistency, fresh comment IDs, unchanged resident
and foreign originals, immutable exported source, one history entry and exact
document undo/redo. These are command-boundary tests, not evidence of a foreign
clipboard insertion toolbar flow. Four focused cases pass.

Removed the equivalent old cases, their participant factories/constants and
unused legacy clipboard/type imports. Exact pre-edit source, digest and mapping
are in workbook-insert-copy-foreign-retirement.json. Other insertion coverage
remains. No product or performance changes.

All 1,814 session tests / 355 files, session build, root checks and git diff --check
pass. Logs: .tmp/foreign885-focused.log, .tmp/foreign885-session.log,
.tmp/foreign885-build.log and .tmp/foreign885-check.log. Broad checkpoint 869
remains latest full workspace/browser evidence. Final architecture, adapter and
source cleanup gates remain open; performance review remains deferred.

### Increment 886 — inserted-copy overflow rejection

Migrated six original edge-overflow cases to current session commands in
workbook-insert-copy-overflow-retirement.test.ts. Original 6x6 grids, A1 source,
D3/down/D6 edge and C4/right/F4 edge, text fixtures and same/cross-sheet variants
are retained. Protected fixtures preserve open Overflow input editable ranges
and insertion permissions; current definitions explicitly include the defaults
that the old API normalized. The protected edge remains empty before insertion.

Each rejection specifically reports invalidCellShift. The complete session
snapshot, workbook identity, capture identity/export and visible clipboard
remain unchanged, with no workbook publication. This covers document,
protection, revision, history and selection atomicity. Six focused cases pass;
original pre-edit source/digest/mapping are archived in
workbook-insert-copy-overflow-retirement.json. Removed only equivalent legacy
cases; rich-bundle, persistence and structured-object restrictions remain.
No product or performance changes.

All 1,814 session tests / 356 files, session build, root checks and git diff --check
pass. Logs: .tmp/overflow886-focused.log, .tmp/overflow886-session.log,
.tmp/overflow886-build.log and .tmp/overflow886-check.log. Broad checkpoint 869
remains latest full workspace/browser evidence. Remaining source/architecture
and adapter gates remain open; performance optimization remains deferred.

### Increment 887 — inserted-copy structured-object guards

Migrated all eight original down/right merge, table, spill and PivotTable
restriction cases to workbook-insert-copy-owner-guards-retirement.test.ts.
Retained 10x10 grid, H8 source, B2:C2/B2:B3 merges, Name/Value and Tea/2 B2:C4
table with B3 target, and SEQUENCE(2,2) at B1 with B2 target and full formula
packs. Pivot source retains Region/Sales, East/10, West/20 and new-sheet A1
output; the explicit current definition matches the legacy automatic Region
rows and Sum of Sales measure. Target remains the first interior report row.

Fixture checks establish the merge/table ranges, computed spill values, whole
Pivot report range and occupied target before rejection. Current workbook
identity, complete session snapshot, captured document, clipboard visibility,
history and selection are preserved with zero workbook publication. All eight
focused cases pass. Legacy spill annotations are replaced by current computed
outputs and unchanged snapshot identity. No ordinary paste substitutes for
insertion, and no product or performance changes were made.

Removed the old cases and now-unused restriction factory, formula-pack import
and shift type import. Exact pre-edit source/digest/mapping are archived in
workbook-insert-copy-owner-guards-retirement.json. Rich-bundle and persistence
cases still remain before the insert-copy harness can be retired.

All 1,814 session tests / 357 files, session build, root checks and git diff --check
pass. Logs: .tmp/owners887-focused.log, .tmp/owners887-session.log,
.tmp/owners887-build.log and .tmp/owners887-check.log. Broad checkpoint 869
remains latest full workspace/browser evidence. Remaining architecture, adapter
and legacy source gates stay open; performance optimization remains deferred.

### Increment 888 — copied insertion and host save failure

Moved the original down/right 10x10 cross-sheet A1 persisted-copy/D4 target
fixtures into the existing app-owned insertion failure suite. The current
contract intentionally differs from legacy synchronous save rollback: after a
command publishes, a host save failure reports an error and preserves both the
committed document and previous saved bytes. Retry saves the retained document.
This contract already exists in workbook-session-persistence and its insertion
failure tests; this increment does not change product behavior.

The two new cases invoke session.insertCopiedCells and verify exactly one
publication/history entry, unchanged source, correctly shifted target, retained
capture with hidden overlay, one failed save/error, no rollback, duplicate-retry
coalescence, no publication on retry, successful reload and exact persisted
undo/redo. They reuse the host fixture's disk-unavailable error with exactly-once
identity assertion rather than the original error text. All four focused host
failure tests pass (two existing plus two new).

Removed the old rollback suite, prepareSmallCopy and rejection helpers, and
unused legacy workbook/session imports. Exact pre-edit source/digest and explicit
contract mapping are archived in workbook-insert-copy-save-retirement.json.
The rich-copy suite/harness remain. Performance optimization remains deferred.

Increment 888 validation follow-up: the initial session run terminated with
three test timeouts and five worker-start timeouts (no assertion mismatch).
The host persistence directory passed 125 tests / 28 files; session and app
builds passed. A full session rerun uses two workers without changing timeout
limits. The evidence checker correctly rejected the changed source fingerprint
of insert-copied-failure.test.ts. Review proved the entire original source prefix
(including all helpers and the mapped test) byte-identical; only the two new
cases were appended. Updated that one reviewed source fingerprint and recorded
the review in workbook-runtime-parity-evidence.json. Root checks then passed,
including all 871 reviewed parity obligations. Initial failure logs are retained;
they are not counted as successful session verification.

The full two-worker rerun passes: 1,812 session tests / 357 files, with the two
migrated cases now in app host coverage (125 persistence tests / 28 files).
Session/app builds, final root checks and git diff --check pass. Final logs:
.tmp/save888-session-final.log, .tmp/save888-persistence.log,
.tmp/save888-build.log, .tmp/save888-app-build.log and
.tmp/save888-check-final.log. Broad checkpoint 869 remains latest full
workspace/browser evidence. This closes increment 888 verification, not the
remaining rich-copy, architecture, adapter or legacy-source gates.

### Increment 889 — final insert-copy rich bundle and harness retirement

All ten remaining insert-copy invariant cases now use current session commands
in workbook-insert-copy-rich-bundle-retirement.test.ts: four same/cross-sheet
and down/right rich transfers, four exact history/publication cases, repeated
I10 insertion and cut insertion with source clearing and retargeted hyperlink.

The original 14x14 CopySource/CopyTarget, A2:B3/E5:F6 geometry, Source/formula/10/20
cells and formats, range link/tooltip, Ada note, original Copy Author UUID,
timestamp and mention, blue dashed border, Source CF/DV, and Lane/peer/tail
fixtures with Grace note/external link/green double border/Lane CF/DV remain.
Each displacement is exactly two cells. Source preservation retains the old
CF-priority normalization; copied comments use the unchanged semantic/fresh-ID
helper. Lane rule IDs/ranges, all rich stores, translated formulas, clipboard
identity/export, hidden overlay, full document undo/redo, public history depths
and one revision/publication per operation are checked.

Setup uses a current atomic batch and explicitly clears history before capture.
Public history depths replace private stack-entry types. All ten focused cases
pass. Removed insert-copy-cells-invariants.test.ts and its sole-consumer helper
only after checking references. Both original sources, digests and mapping are
archived in workbook-insert-copy-rich-bundle-retirement.json. No product or
performance changes; other legacy session areas remain to retire.

All 1,812 session tests / 357 files pass with two workers, as do the session
build, root checks and git diff --check. Logs: .tmp/rich889-focused.log,
.tmp/rich889-session.log, .tmp/rich889-build.log and .tmp/rich889-check.log.
Broad checkpoint 869 remains latest full workspace/browser evidence. Completing
this suite retirement does not close remaining cut/delete/Pivot session source,
architecture, or adapter gates. Performance review remains deferred.

### Increment 890 — cut insertion overflow owners

Clipboard API audit found remaining callers in cut, PivotTable, metamorphic and
app interoperability tests; no API was removed speculatively. Migrated ten
original cut-overflow cases into workbook-insert-cut-overflow-retirement.test.ts:
occupied edge down/right; protected open Overflow input same/cross-sheet
and down/right; external complete bubble chart down/right; external cell, CF,
custom/numeric DV and OverflowOwner named formula down/right.

Preserved 6x6 grids, A1 cut source, D3/D6 and C4/F4 target/edge geometry, texts,
blank metadata-owned edges, Sheet2-qualified formulas and every chart title,
axis, source, category and series reference. Current protection definitions
explicitly include defaults; validation includes required formula anchors and
original default reject/allowBlank behavior. Physical chart sizing uses current
host-independent defaults. Exact source, digests and mapping are archived in
workbook-insert-cut-overflow-retirement.json.

All ten focused cases pass. Each rejects with invalidCellShift and preserves the
entire session snapshot, workbook identity, revision, history, selection,
protection, cut mode/capture/export and visible overlay, with zero workbook
publication. Other cut cases/helpers remain. No product/performance changes.

All 1,812 session tests / 358 files pass with two workers; session build, root
checks and git diff --check pass. Logs: .tmp/cut890-focused.log,
.tmp/cut890-session.log, .tmp/cut890-build.log and .tmp/cut890-check.log.
Broad checkpoint 869 remains latest full workspace/browser evidence. Legacy
source, architecture and adapter gates remain open; optimization stays deferred.

### Increment 891 — final cut insertion rejection-suite retirement

Migrated twelve remaining rejection-suite cases into current-session source-
guard and owner-guard tests. Original 10x10, A1 old/newer source with D4 target,
Blocked/Allowed validation, C6/F3 source overlapping C3 valuable target, and
successful cross-sheet D4-to-D4 down/right cuts remain. Current staleCutSource
and dataValidation rejections retain the full session/workbook/capture with no
publication; validation failure explicitly exposes error feedback. Successful
cross-sheet moves consume the clipboard and add exact document undo/redo.

The four original down-only restrictions retain H8 cut source, B2:C2 merge,
Name/Value Tea/2 B2:C4 table targeted at B2, SEQUENCE(2,2) at B1 targeted at B2,
and Region/Sales East10/West20 Pivot on a new sheet targeted at its first
interior row. The table target intentionally differs from the previously
migrated copy case (B3). Current computed spill outputs and whole report extent
replace private legacy spill/result annotations. All twelve focused cases pass.

Removed the old rejection describe, its three unused setup/assertion helpers
and obsolete workbook/session/formula-pack imports. Exact pre-edit source,
digest and mapping are in workbook-insert-cut-source-guards-retirement.json.
The successful rich bundle, composed-reference and history suite remains.
No product or performance changes.

All 1,812 session tests / 360 files pass with two workers, along with session
build, root checks and git diff --check. Logs: .tmp/source891-focused.log,
.tmp/source891-session.log, .tmp/source891-build.log and .tmp/source891-check.log.
Broad checkpoint 869 remains latest full workspace/browser evidence. Remaining
legacy-source, architecture and adapter gates stay open; optimization deferred.


## Increment 892 — full workspace and compiled-browser acceptance

Full npm test passes all builds/root checks and 11,644 tests / 1,710 files across
37 workspaces, including 976 app tests / 145 files. All 193 compiled-browser
cases in 12 sequential groups pass with 3,005 assertions and no retries against
the completed build. Source/config/test digest covers 3,576 files and is
unchanged throughout. Evidence: workbook-acceptance-892.json,
.tmp/full-workspace-892.log and .tmp/release892-browser.log. This checkpoint
covers migrations and legacy API/text-paste/history cleanup through 891,
including old insert-copy suite/harness and cut rejection-suite retirement.
The transient worker/test timeouts from increment 888 do not recur.

Six legacy facets and 21 non-test session files importing the old workbook
remain. Test-harness retirement does not establish implementation retirement;
source cleanup and final schema/adapter/architecture review remain open.
Bundle size remains 4,297,821 raw / 1,109,312 gzip bytes, 1,362 above the unchanged
gzip ceiling; other limits pass. No optimization or budget relaxation performed.

### Increment 893 — final cut bundle/reference/history harness retirement

Migrated all twelve remaining original successful cut-insertion cases to
workbook-insert-cut-bundle-retirement.test.ts. Each same/cross-sheet and down/right
combination retains the full 14x14 Inputs/Report/Audit fixture: A2:B3 to E5:F6,
original Source/formula/10/20 formats, external links, notes, threaded comment
identities and mentions, blue dashed/green double borders, source/Lane CF/DV,
Lane peer and twice-shifted tail. Rich source clears completely; cut comment
identities survive the move unchanged.

Composed-reference checks retain MovedSource/ShiftedLane/ComposedOwner names,
Audit formula/CF/custom DV, H1:I3 InsertCutOwners calculated column, detached
original-ID Pivot source, H8 column chart with source and lane category, and
A8 Jump hyperlink. The moved source formula follows both its moved self-reference
and shifted E7/G5 lane, preserving Report qualification across sheets. Current
canonical document loading retains the detached Pivot source without fabricating
a report; the public table formula command authors calculated-column metadata.
Required DV formula anchor A6 is explicit.

History checks retain one revision/publication per insertion, undo and redo,
exact full documents, public undo/redo depths, target selection and consumed cut
clipboard remaining empty after history navigation. Private stack entry types
are replaced by those public guarantees. All twelve focused cases pass.
Deleted the sole-consumer old suite and helper after reference review. Exact
sources/digests/mapping are in workbook-insert-cut-bundle-retirement.json.
No product or performance changes; other session legacy areas remain open.

All 1,812 session tests / 360 files pass with two workers, along with session
build, root checks and git diff --check. Logs: .tmp/bundle893-focused.log,
.tmp/bundle893-session.log, .tmp/bundle893-build.log and .tmp/bundle893-check.log.
Broad checkpoint 892 remains latest full workspace/browser evidence; this
subsequent test-only retirement is separately verified. Final legacy-source,
architecture and adapter gates remain open; optimization stays deferred.

### Increment 894 — final seeded session clipboard-insertion caller

Moved the four original clipboard-insert-cells seeds from the mixed legacy
metamorphic suite to workbook-seeded-clipboard-insert-retirement.test.ts. The
generator and direction-then-cut random draw order are unchanged. The replacement
also exercises the fifth shared seed, adding one case beyond the original four.
Retained 24x12 grid, I9 source/B2 target, insert-seed/shift-me text, original
external hyperlinks, Insert/Shifted notes, and exact two-person comment fixture
with mention, reply and done state. Copy requires fresh identities; cut retains
identities. Source preservation/clearing and shifted destination annotations
remain checked with one public history entry and exact full document undo/redo.
Current clipboard retained/consumed and hidden-overlay assertions are added.

All five focused cases pass. Removed the old generated test and its now-unused
copied-comment helper import, leaving the
shared helper and remaining seeded cases unchanged. Original source/digest,
helper fingerprint and mapping are in workbook-seeded-clipboard-insert-retirement.json.
No session test now calls the old clipboard.insertCells; native and XLSX bridge
round-trip suites still call it, so removing the API now would be premature.
Those suites are the next insertion API retirement dependency. No product or
performance changes.

All 1,813 session tests / 361 files pass with two workers (one added shared seed).
The first build identified the now-unused old copied-comment import; removing it
made the final session build pass. Final root checks and git diff --check pass.
Logs: .tmp/seed894-focused.log, .tmp/seed894-session.log,
.tmp/seed894-build-final.log and .tmp/seed894-check-final.log. Broad checkpoint
892 remains latest full workspace/browser evidence. Native/XLSX insertion
consumers and final legacy/architecture/adapter gates remain; optimization deferred.

### Increment 895 — native insertion round-trip retirement

Migrated all three native Insert Copied Cells cases to current session commands
and RuntimeMsheetFormatAdapter. The down/right 24x16 Inputs/Report/Audit fixture
retains A1:B3/E5:F7, Region/Sales/East/West and formulas, all original formatting,
range hyperlink/tooltip, note, two-person root/reply/mention/done metadata and
UUID uniqueness assertions, border, six lane cells, Audit formula, names, CF,
range-list warning validation, original Pivot source and field IDs/measure at
Audit A11, and the named bubble chart at I3 with source/category/all series refs.
Existing-source pivot creation preserves the original source ID after canonical
load. The renamed Copy Origin case retains all original E6/I10 formulas, lane
values, source/target CF and custom/numeric DV anchors and captured source name.

The original ownership assertions remain, with a coordinate/content projection
for current document cell arrays. Export/import compares the entire unprojected
canonical document exactly and has no diagnostics; reloading that imported
document into the current runtime must also retain exact equality. Legacy
migration-version metadata is replaced by the supported native-v2 contract;
old-native compatibility remains outside scope. Warning checks use semantic
kind and exact issue location instead of localized legacy message text.

All three focused cases and 91 native-format tests / 27 files pass. The initial
build found mutable helper types against immutable runtime snapshots; these
were corrected to Immutable<WorkbookDocument>. The original test source/digest
and mapping are archived in workbook-native-insert-copy-retirement.json and the
old test is deleted. Only XLSX bridge tests still call the old insertion API.
No product or performance changes.

Final native-format build, root checks and git diff --check pass. Logs:
.tmp/native895-focused-final.log, .tmp/native895-suite.log,
.tmp/native895-build-final.log and .tmp/native895-check-final.log. Broad
checkpoint 892 remains latest full workspace/browser evidence. Final legacy
source/architecture/adapter gates remain open; optimization stays deferred.

### Increment 896 — XLSX insertion round-trip retirement

Migrated all three original XLSX insertion cases to current session commands and
RuntimeWorkbookXlsxAdapter. Down/right fixtures retain the original supported
cell formulas, annotations and thread identity assertions, borders, named ranges,
conditional formats, and range-list validation. Current canonical cell arrays
are projected only for assertions. The foreign participant collision uses a
serialized portable capture and public range.paste insertion, retaining original
participant metadata/rebasing, uniqueness, resident/source preservation and
shifted lane assertions, with immutable capture and runtime reload checks added.
Legacy injected clipboard state maps to portable capture, not toolbar behavior.

The initial focused run identified two existing current-adapter export diagnostics:
historical CF formula bindings on Inputs and Report export as current expressions.
The replacement explicitly asserts these diagnostics and all original resulting
formulas; import remains diagnostic-free. The foreign case has no diagnostics.
This is an explicit adapter compatibility mapping, not suppressed warnings or a
product change. Original source, SHA256 and mapping are archived in
workbook-xlsx-insert-copy-retirement.json; the old test is deleted.

All three focused cases and all 127 XLSX bridge tests / 21 files pass. Package
build, root checks and git diff --check pass. Logs: .tmp/xlsx896-focused-final.log,
.tmp/xlsx896-suite.log, .tmp/xlsx896-build.log and .tmp/xlsx896-check.log.
No test/app caller of the old clipboard.insertCells remains; only its old facet
implementation calls insertClipboardCells. Its implementation/helper dependency
cleanup is next. Broad checkpoint 892 remains latest full workspace/browser
evidence; final architecture and adapter gates remain open. Performance remains
deferred with existing gaps recorded and budgets unchanged.

### Increment 897 — unused legacy insertion API removal

After increment 896 removed the final caller, removed the old clipboard.insertCells
facet method/interface and insertClipboardCells dispatcher, copy/cut insertion
implementations, insertion shift planner/type, raw copy/cut write builders, raw
copy metadata builder, copy-reference host resolver and source-bounds helper.
Removed the now-unused insertion shift public type/export and imports. Repository
search confirms no caller remains. Shared ordinary-paste helpers remain intact;
the current runtime insertion commands and behavior are unchanged.

This is a deletion-only change: 452 lines across clipboard-actions.ts,
clipboard-session.ts, clipboard.ts and index.ts. Exact pre-edit source and SHA256
are preserved in workbook-legacy-insert-api-retirement.json. The first build
identified five orphan imports and the source-bounds helper, which were removed.
All 1,813 session tests / 361 files pass with two workers. Final session build
and production app build pass; the app build still reports the known chunk-size
warning. No performance tuning or budget changes. Logs:
.tmp/insert897-session.log, .tmp/insert897-build-final.log,
.tmp/insert897-app-build.log and .tmp/insert897-check-final.log.

Root boundary/parity checks and git diff --check pass. Broad checkpoint 892
remains the latest full workspace/browser evidence; this cleanup does not claim
final architecture or adapter completion. Ordinary legacy paste and other
remaining session facets still require consumer migration before deletion.

### Increment 898 — seeded Paste Special migration and copy-outline fix

Migrated all five original seeded Paste Special cases to current runtime APIs,
retaining the shared seed/mode mapping and PRNG call order. The original 24x12
fixture retains numeric/formula sources, blue bold formatting, right border,
list validation, 173/81 column widths, E5 target and preceding value, destination
hyperlink/note/thread, arithmetic, transpose and skip-blanks choices. Original
mode-specific assertions remain. Exact whole canonical document undo/redo and
history depths replace the partial legacy range projection. Original source and
SHA256 are preserved in workbook-seeded-paste-special-retirement.json; the old
five-case group and unused clipboard option types are removed.

An added outline assertion exposed that successful current Paste Special did
not dismiss its copy outline, unlike the old facet. Both local and imported
Paste Special submissions now pass the existing clipboardDismissalEpoch to the
commit handler. This preserves the copied content and dismisses only the outline
from the submitted clipboard epoch. Two added tests verify local/imported commit
dismissal and a newer copy made while the paste is queued: the original target
is written, and the newer clipboard and visible outline survive. No optimization
or performance budget change. Seven focused replacement/regression cases pass.

Validation logs: .tmp/seed898-focused-final.log, .tmp/seed898-session.log,
.tmp/seed898-build.log, .tmp/seed898-app-build.log and .tmp/seed898-check.log.
Session and production app builds, root checks and git diff --check pass.
Broad checkpoint 892 remains the latest full workspace/browser evidence.
Remaining seeded rich paste, shifts and rejection groups still use the legacy
session; final architecture/adapter/product audits remain open.

Final full session result: all 1,815 tests / 362 files pass with two workers.

### Increment 899 — seeded cell-shift inverse/history migration

Migrated the four original seeded insert/delete cell-shift cases and added the
fifth shared seed. Same PRNG direction, 24x12 fixture, B2 seed text and original
hyperlink/note/thread, adjacent tail, and F1=B2 formula now run through current
session.shiftSelectionCells. Original shifted metadata and B3/C2 reference
assertions remain; shifted tail and both history depth stacks are also checked.
The old generated cell-shift group is removed. Original source/digest and mapping
are archived in workbook-seeded-cell-shift-retirement.json.

The initial inverse comparison exposed fresh recalculation time/random seed in
results.evaluation and results.formulaEvaluations. These are omitted only when
comparing two separate inverse edits; all authored data and calculated results
remain compared across the entire canonical document. Every actual undo/redo
compares exact canonical documents, including evaluation metadata; delete redo
compares its own committed document. This replaces the old partial range/value
projection without treating a fresh calculation as identical history identity.
No product or performance changes.

All five focused cases pass. Session build, root checks and git diff --check pass.
Logs: .tmp/seed899-focused-final.log, .tmp/seed899-session.log,
.tmp/seed899-build.log and .tmp/seed899-check.log. Broad checkpoint 892 remains
latest full workspace/browser evidence. The seeded legacy file now contains
rich-paste and merged/Pivot rejection cases only; migration and final gates remain.

Final full session result: all 1,816 tests / 363 files pass with two workers.

### Increment 900 — seeded rich-paste migration

Migrated four original seeded rich-paste cases plus the fifth shared seed to
current session APIs. Preserved PRNG cross-sheet/cut/value/target ordering,
24x12 Source Data/Target Data, B2:C2 overlap or cross-sheet targets, F2 peer,
original format/top border/list validation, note/thread and hyperlink/tooltip,
annotated target clearing, source clearing/preservation and moved formula refs.
Mutable JSON copies of exported portable captures replace legacy mutable payload
clones; original exports remain unchanged after note/person/mention mutations.
Portable captures use absolute source coordinates, corrected after the initial
fixture run. Copies require fresh comment/mention identities using the existing
semantic helper; cuts retain identities. Exact whole canonical document history
replaces partial range projections, with undo/redo depth assertions retained.

Removed the old generated group, writeRichSource, now-unused imports and
withoutHistory helper. Original source/digest and mapping are archived in
workbook-seeded-rich-paste-retirement.json. The first build identified the unused
withoutHistory helper; the final build passes after removal. Five focused cases
and all 1,817 session tests / 364 files pass. Root checks and git diff --check pass.
Logs: .tmp/seed900-focused-final.log, .tmp/seed900-session.log,
.tmp/seed900-build-final.log and .tmp/seed900-check.log. No product/performance
changes. Broad checkpoint 892 remains latest full workspace/browser evidence;
merged/Pivot rejection cases remain in the old seeded file, and final gates remain.

### Increment 901 — final seeded rejection cases and file retirement

Migrated the remaining two 24x12 merged/Pivot paste rejection cases. Merge keeps
A1 source captured before D4:D5 merge and D4 destination, absent target cell,
empty history and retained capture. Pivot keeps Region/Sales North10 South20,
original range-mutation-pivot-source ID/field IDs and range-mutation-sales-sum
measure, A8 anchor, F1 source and A9 target. Canonical source load followed by
existing-source pivot.create preserves the original identity. Report/target
existence is explicitly checked before attempting paste.

Both current commands reject with invalidRangeCopy. This explicitly replaces
legacy merge success/no-op and protectedPivotTableRegion return shapes while
preserving atomic refusal. Exact full snapshot/workbook identity, empty history,
unchanged exported capture and no workbook publication strengthen the old
partial projection checks. Removed the final legacy seeded file; original source
and mapping are in workbook-seeded-paste-guards-retirement.json. Its other groups
were migrated in increments 894 and 898–900. Shared helpers remain in use.

Both focused cases and all 1,817 session tests / 364 files pass. Session build,
root checks and git diff --check pass. Logs: .tmp/seed901-focused-final.log,
.tmp/seed901-session.log, .tmp/seed901-build.log and .tmp/seed901-check.log.
No product or performance changes. Legacy paste consumers remain in the Pivot
session suite, native/XLSX range-mutation roundtrips and app replacement-to-legacy
clipboard interoperability suite; these block deleting ordinary legacy paste.
Broad checkpoint 892 remains latest full workspace/browser evidence; final
architecture/adapter/product gates remain open and performance remains deferred.

### Increment 902 — Pivot generated-value clipboard migration

Migrated the copy/paste portion of the original generated Pivot result test to
current APIs. Preserved 20x10 Region/Units/Sales source, East2/20 West3/30,
separate report, Sum of Units/Sales, sales displayFormat0.00, mixed C2:E2 generated
value/blank/Note TSV, full A1:C4 report TSV, F7 paste, H8=20 and H10=50, then
source sales25/explicit refresh with generated25 and pasted20. Canonical literal
content/value replaces old materializedValue/source parsing metadata. Authored
literal presence verifies pasted cells are durable, and exact document undo/redo
adds history coverage. The initial assertion incorrectly accessed authored cells
through sheet metadata; it now reads the canonical document's sheet cells.

The final Cut-to-Copy assertion remains in a smaller legacy test retaining the
formatted/refreshed report fixture. The current runtime captures Cut as Cut;
resolving that behavior requires a separate review, and it is not silently
substituted here. No old paste call remains in pivot-table-session.test.ts.
Original source/case/digest and mapping are in
workbook-pivot-copy-values-retirement.json. No product/performance changes.

The focused replacement, session build, root checks and git diff --check pass.
Logs: .tmp/pivot902-focused-final.log, .tmp/pivot902-session.log,
.tmp/pivot902-build.log and .tmp/pivot902-check.log. Native/XLSX range roundtrips
and app clipboard interoperability still call old paste. Broad checkpoint 892
remains latest full workspace/browser evidence; final gates remain open.

Final full session result: all 1,818 tests / 365 files pass with two workers.

### Increment 903 — Pivot Cut fallback correctness fix and retirement

Reviewed the retained Cut-to-Copy assertion from increment 902 against the current
move guard. validateMoveRangeOwners rejects every generated Pivot source, so
capturing such a selection as cut yielded an unusable pending move. Restored the
original session behavior: contiguous Cut selections intersecting a retained
Pivot report become displayed-value copy captures. Uses semantic report ranges
and bounded work in captureWorkbookClipboard. Existing multi-range Cut rejection
runs first; ordinary cuts remain cuts. No renderer/app geometry or format logic.

Three regression cases failed before the fix and pass afterward: full report,
partial generated cell and mixed generated/blank/authored selection. They retain
the original 20x10 Region/Units/Sales East2/20 West3/30 fixture, second-measure
0.00 format, source Sales25 refresh, visible copy overlay and unchanged report.
They additionally paste frozen25 at F7, retain mixed Note at both source/target,
retain the copy capture and verify exact canonical undo/redo and one history
entry. The original current copy regression also still passes (four focused cases).
Removed the old legacy Cut assertion; exact source/digest and mapping archived
in workbook-pivot-cut-retirement.json. This resolves the behavioral question
recorded in increment 902 rather than accepting divergent behavior.

Session and production app builds, root checks and git diff --check pass. Logs:
.tmp/pivot903-before.log, .tmp/pivot903-focused.log, .tmp/pivot903-session.log,
.tmp/pivot903-build.log, .tmp/pivot903-app-build.log and .tmp/pivot903-check.log.
No performance optimization or budget change. Broad checkpoint 892 remains
latest full workspace/browser evidence; final gates and remaining legacy
native/XLSX/app clipboard consumers remain open.

Final full session result: all 1,820 tests / 365 files pass with two workers.

### Increment 904 — native range-mutation round-trip retirement

Migrated all three original 24x14 copy/paste, cut/paste and cell-shift fixtures
to current session commands and RuntimeMsheetFormatAdapter. Original mutation
assertions remain: A1:B2->D4 copy formula/notes/hyperlink/list validation,
A6:B6->F6 cut source clearing/formula/comment UUID+timestamp/numeric validation,
and A1:C1 insert-down formula/Grace note/table/merge movement. Original colors,
red solid3 borders, links, literal values and table Open criterion are retained;
table filter criteria are explicitly asserted after movement.

All three compare the entire canonical document exactly after native-v2 export
and import, with no diagnostics, then reload through loadWorkbookSession and
compare exact equality again. Legacy migration-version metadata is replaced by
the supported current native-v2 contract; old-native compatibility remains out
of scope. The initial run identified the adapter's required options argument;
passing the standard empty options fixed the fixture setup.

Removed the entire legacy native range-mutation suite; source/digest and mapping
are in workbook-native-range-mutation-retirement.json. No old paste caller now
remains in the native-format package. No product/performance changes. All three
focused cases and all 91 native-format tests / 27 files pass, along with package
build, root checks and git diff --check. Logs: .tmp/native904-focused-final.log,
.tmp/native904-suite.log, .tmp/native904-build.log and .tmp/native904-check.log.
Broad checkpoint 892 remains latest full workspace/browser evidence. XLSX and
app interoperability paste consumers and final correctness/architecture gates
remain; performance stays deferred.

### Increment 905 — XLSX range-mutation round-trip retirement

Migrated all three original 24x14 copy/paste, cut/paste and cell-shift fixtures
to current session commands and RuntimeWorkbookXlsxAdapter. Original values,
formulas, coordinates, colors, red solid3 borders, hyperlinks/notes, thread UUID
and timestamp, literal/numeric validation, ShiftTable Open filter and merge
movement remain. Original projectWorkbook checks are retained: all authored cell
inputs/formats/links/notes/threads, per-cell borders over the original bounds,
complete validation conditions/presentation/ranges, filters, merges, names and
table columns/filter/header/totals/style/range. Only canonical cell-array/content
projection and immutable types replace the old document representation.

Initial comparison found the reader's legacy-compatible literal list condition
values alongside source.values. The original domain normalizer also populated
both fields. Fixtures now explicitly retain that shape; no condition comparison
is omitted. Export and import remain diagnostic-free; a current runtime reload
adds the same supported-feature comparison after import. Original source/digest
and mapping are archived in workbook-xlsx-range-mutation-retirement.json and the
old suite is deleted. No product/performance changes.

Three focused cases and all 127 XLSX bridge tests / 21 files pass, along with
package build, root checks and git diff --check. Logs: .tmp/xlsx905-focused-final.log,
.tmp/xlsx905-suite.log, .tmp/xlsx905-build.log and .tmp/xlsx905-check.log.
App replacement-to-legacy clipboard interoperability is the remaining old paste
consumer found by repository search. Broad checkpoint 892 remains latest full
workspace/browser evidence; final gates remain open and optimization deferred.

### Increment 906 — app legacy-MIME consumer retirement

Retained all three original browser copy/cut producer fixtures and legacy MIME
wire assertions, replacing the old engine/session consumer with production
legacy-MIME decoding and current runtime consumption. The compatibility flavor
remains supported: both MIME flavors, rich formula/note/link/border/CF/DV
relocation, validation rejection, width144 Paste Special, private disjoint-gap
exclusion/target-gap preservation, detached external Cut/source preservation,
literal/formula/error/numeric/bool values and captured-value Paste Special remain.

The decoder requires the real emitted text/plain binding for new producer data;
the initial fixture omitted it and correctly rejected the payload. Mismatched
text rejection is now explicitly asserted. Current canonical literal =text needs
no parser escape apostrophe, and tagged error values replace SpreadsheetError
instances; exact literal kind/input/value/text-source is asserted. The added exact
literal assertion initially omitted its source metadata, then was completed.
No production behavior changed. This retires the obsolete engine consumer,
not the clipboard wire format or compatibility decoder.

Original source/digest and mapping are archived in
workbook-app-legacy-mime-retirement.json; replacement-to-legacy-clipboard.test.ts
is deleted and workbook-legacy-mime-roundtrip-retirement.test.ts replaces it.
All three focused cases, production app build, root checks and git diff --check
pass. No test/app caller of clipboard.paste/pasteSpecial/pastePayload remains;
implementation removal now requires checking direct helper consumers. Logs:
.tmp/clipboard906-focused-final.log, .tmp/clipboard906-app.log,
.tmp/clipboard906-build.log and .tmp/clipboard906-check.log. Broad checkpoint
892 remains latest full workspace/browser evidence; final gates remain open.
Performance gaps remain deferred with budgets unchanged.

Final full app result: all 976 tests / 145 files pass.

### Increment 907 — unused legacy paste implementation retirement

Removed the uncalled legacy clipboard.paste, pastePayload and pasteSpecial APIs,
result type/export, implementation dispatchers, overloaded applyClipboardPaste
and their private dependency graph: tiling/target bounds, formula/value writes,
arithmetic, metadata plans and ownership checks. Removed paste-only history,
validation feedback and selection construction context wiring from the clipboard
facet and SpreadsheetSession host. Copy/cut/TSV/payload export remain for existing
consumers; all ten retained clipboard-actions function bodies match the archived
pre-edit source exactly. Current runtime paste and legacy-MIME format adapters
are untouched.

Net removal is 1,129 lines across clipboard-actions.ts, clipboard-session.ts,
SpreadsheetSession.ts and index.ts. Exact source/digests are archived in
workbook-legacy-paste-api-retirement.json. The cleanup script stopped on a string
method typo after its first edits; its remaining edits were applied sequentially,
then imports/context/export cleanup completed. The initial build observed that
intermediate state; final session and production app builds pass. Root checks
and git diff --check pass. Repository search finds no remaining removed API/helper
references. No performance optimization or budget change.

Logs: .tmp/paste907-build-final.log, .tmp/paste907-app-build.log,
.tmp/paste907-session.log and .tmp/paste907-check.log. Full app coverage from906
passed976/145 before this unused implementation removal. Broad checkpoint892
remains latest full workspace/browser evidence; remaining legacy copy consumers,
other facets/helper modules and final correctness/architecture gates remain.

Final full session result: all 1,820 tests / 365 files pass with two workers.

### Increment 908 — orphaned rule-paste helper cleanup

Removed the unused conditional-format paste planner/range transforms and the
validation paste planner/write/tiling/coalescing/copy-plan helper graph left by
907. Retained the dependencies of conditional-format capture, relative selection
capture and data-validation capture for remaining legacy copy consumers. All
thirteen retained function bodies match pre-edit source exactly. The production
current runtime rule-copy paths are unchanged.

Net removal is 701 lines across conditional-format-clipboard.ts (532->344),
data-validation-clipboard.ts (227->12) and data-validation-copy.ts (441->143).
Original source/digests and mapping are archived in
workbook-legacy-paste-rule-retirement.json. Repository search confirms removed
planner/transform exports have no remaining callers. Session and production app
builds, root checks and git diff --check pass. No performance optimization or
budget changes. Logs: .tmp/rules908-session.log, .tmp/rules908-build.log,
.tmp/rules908-app-build.log and .tmp/rules908-check.log. Broad checkpoint892
remains latest full workspace/browser evidence; remaining legacy copy/facet
consumers and final correctness/architecture/adapter gates remain open.

Final full session result: all 1,820 tests / 365 files pass with two workers.

### Increment 909 — historical clipboard fixtures replace legacy producer

Captured three verbatim JSON payloads from the original unchanged producer
fixtures in legacy-workbook-clipboard.test.ts: rich B3:C3 copy, disjoint A1/A3
copy and A1 cut. The original four tests passed with capture instrumentation.
Removed that instrumentation and old engine/session execution, and stored the
payloads as fixtures/legacy-clipboard-{rich,disjoint,cut}.json. Original source,
producer provenance and exact fixture SHA256 values are archived in
workbook-legacy-clipboard-fixtures-retirement.json. Serialized opaque identity
objects remain verbatim; payloads are neither fabricated nor normalized.

The same decoder/current consumer assertions remain: cached formula results,
column width, moved formula/value, effective formatting, border/validation,
disjoint CF population with excluded middle cell, malformed/oversized/unselected
input rejection and materialized formula-looking literal text. Detached Cut
source preservation now uses a separate current source workbook with the original
1/100/9 values and exact unchanged document assertion. Tests guard against old
workbook/session entry imports. All four focused cases pass. Compatibility wire
format remains supported; no production/performance change.

Production app build, root checks and git diff --check pass. Logs:
.tmp/clipboard909-capture.log, .tmp/clipboard909-focused.log,
.tmp/clipboard909-app.log, .tmp/clipboard909-build.log and
.tmp/clipboard909-check.log. Repository search now locates old clipboard
copy/cut/payload/overlay readers only in delete-cells-invariants.test.ts and its
helper. Broad checkpoint892 remains latest full workspace/browser evidence;
final correctness/architecture/adapter gates remain open, optimization deferred.

Final full app result: all 976 tests / 145 files pass.

### Increment 910 — delete listener failure through session and persistence

Migrated both original 8x8 up/left deletion listener-failure cases. Retained
source D3/C4 into C3, copy capture, one revision increment/history entry, earlier
throwing real workbook subscriber, later subscriber execution and error reporting.
Current tests inject subscribers at runtime creation before session subscription;
verify retained capture/hidden outline, one document publication and exact
undo/redo (including further subscriber/error notifications).

The old case's synchronous save count is preserved at its proper current layer:
two actual app persistence tests assert one backend save after flush despite the
earlier workbook listener failure, exact saved reload and persisted undo/redo.
Both layers passed before the old group was removed. Source/digest and mapping
are archived in workbook-delete-listener-retirement.json. No production or
performance change. Remaining delete invariant groups still require migration.

Full session verification with new tests and before the two old cases were
removed passed 1,822 tests / 366 files. After removal, both affected session files
pass all 30 tests; both host persistence cases pass. Session build, subsequent
app build, final root checks and git diff --check pass. Logs:
.tmp/delete910-focused.log, .tmp/delete910-host.log, .tmp/delete910-session.log,
.tmp/delete910-final-focused.log, .tmp/delete910-build.log,
.tmp/delete910-app-build.log and .tmp/delete910-check-final.log. No claim of a
new full-workspace/browser checkpoint:892 remains latest broad evidence.

### Increment 911 — delete merge and table/chart history retirement

Migrated all four original up/left merge-collapse and table-chart detachment
cases to current session.shiftSelectionCells. Retains 8x8 B2:B3/B2:C2 empty
merges deleted at B2 and B2:C3 Category/Value A10 table deleted with a table-source
chart on another sheet at A1. Original merge disappearance, table removal,
chart-source detachment and restoration assertions remain. Entire canonical
documents are compared through undo/redo, with one history entry verified.
Both old groups are removed; source/digest and mapping are archived in
workbook-delete-owner-history-retirement.json. No product/performance changes.

Four focused cases and all 1,820 session tests / 367 files pass. The initial
build found an unused PersistenceAdapter import left after listener-case removal;
it was removed, and final session build, root checks and git diff --check pass.
Logs: .tmp/delete911-focused.log, .tmp/delete911-session.log,
.tmp/delete911-build-final.log and .tmp/delete911-check-final.log.
Remaining rich-lane/rule/reference/guard/persistence cases still depend on the
legacy deletion suite. Broad checkpoint892 remains latest full workspace/browser
evidence; final correctness/architecture/adapter gates remain open.

### Increment 912 — delete rule identity and anchor history retirement

Migrated four original conditional-format/data-validation rule history cases to
the current session. Preserved distinct rule IDs and ordering, deleted table-column
references becoming #REF!, and custom/numeric validation formula reanchoring.
The replacements compare entire canonical documents through undo/redo and verify
one history entry. Removed the two corresponding legacy parameterized groups;
original source, digest and mapping are archived in
workbook-delete-rule-history-retirement.json. No production or performance change.

All four focused cases and all 1,820 session tests / 368 files pass. An initial
build caught optional-array typing in the replacement tests; corrected those
accesses, then final focused tests, session build, root checks and git diff --check
passed. Logs: .tmp/delete912-focused-final.log, .tmp/delete912-session.log,
.tmp/delete912-build-final.log and .tmp/delete912-check-final.log.
Remaining deletion cases still need migration. Checkpoint892 remains the latest
full workspace/browser evidence; this increment does not close the broader gates.

### Increment 913 — delete table-reference history retirement

Migrated both original 6x6 up/left table-reference deletion fixtures to the
current session. T spans B2:B3 with H/1; the other sheet owns the =T[H] cell,
TableFormulaOwner defined formula, =T[H]>0 conditional format and custom
validation. Every original invalidation assertion remains, including stable rule
identity, table disappearance, exact canonical undo/redo and available deletion
after both history operations. Added initial availability and one history entry.
Removed the corresponding old parameterized group; original source, digest and
mapping are archived in workbook-delete-table-reference-retirement.json.

Both focused cases and all 1,820 session tests / 369 files pass. Session build,
root checks and git diff --check pass. Logs: .tmp/delete913-focused.log,
.tmp/delete913-session.log, .tmp/delete913-build.log and .tmp/delete913-check.log.
No production or performance changes. Remaining rich-content, table-context,
guard and persistence deletion cases still require migration. Checkpoint892
remains the latest full workspace/browser evidence; broader gates remain open.

### Increment 914 — shared table-rule success migration and open rejection difference

Migrated the two original heterogeneous-table CF/custom-validation success cases:
6x10 T B2:D3 First/Removed/Last, U F2:H3 First/Other/Last, single B3:H3
=[@Removed]>0 owner, A1 clipboard sentinel, and C2:C3 left deletion. Preserved
availability, rule identity and #REF!>0 result, one history entry, retained capture,
hidden clipboard outline and exact undo/redo. Added precise surviving coverage,
table columns, one publication/revision and detached document reload.

Initial replacement assertions for the two homogeneous-table rejection cases
failed: current per-caller bindings allow that edit. Existing runtime tests and
the rewrite audit describe this capability and its unresolved acceptance/rejection
disposition. Supplemental current session cases now prove positive/negative
formatting and validation behavior in the surviving table, before and after
reload, while the affected and outside contexts remain invalidated. Validation
rejections also preserve workbook/history. These do not establish equivalence to
the original rejection/no-save/no-publication contract. Both old rejection cases
remain intact; only the two success cases were retired. The requirements matrix
now surfaces this open difference explicitly, separate from the static 871/871
report. Original source, digest, mapping and open difference are archived in
workbook-delete-table-context-retirement.json.

All four final focused cases and all 1,822 session tests / 370 files pass.
Session build, root checks and git diff --check pass. Logs:
.tmp/delete914-focused.log (initial behavior mismatch),
.tmp/delete914-focused-final.log, .tmp/delete914-session.log,
.tmp/delete914-build.log and .tmp/delete914-check.log. No production or performance
change. Checkpoint892 remains latest full workspace/browser evidence; remaining
legacy deletion work and final acceptance gates remain open.

### Increment 915 — malformed deletion input retirement

Migrated original diagonal/null malformed shifts to invalid axes on the current
session.shiftSelectionCells command. Retains the 6x6 C3 sentinel/copy fixture and
exact workbook identity/content/revision, history, selection, clipboard capture
and visible outline. Migrated the revoked dispatch envelope to the current
semantic envelope, adding the same populated isolation fixture. An instrumented
actual runtime factory verifies none of the three rejected inputs reaches
workbook submit. The revoked envelope also emits no session publication; invalid
axis queue notifications cannot publish a changed workbook. Current asynchronous
rejected outcomes replace the old false return values. Original source, digest
and mapping are archived in workbook-delete-input-guards-retirement.json.

All three focused cases and all 1,822 session tests / 371 files pass. Session
build, root checks and git diff --check pass. Logs: .tmp/delete915-focused-final.log,
.tmp/delete915-session.log, .tmp/delete915-build.log and .tmp/delete915-check.log.
No production/performance change. Descriptor snapshot, planning failure,
rich-content, persistence and the explicit table-context behavior difference
remain in the legacy deletion suite. Checkpoint892 remains latest broad evidence;
final retirement and acceptance gates remain open.

### Increment 916 — deletion planning availability and no-save retirement

Migrated the original empty 8x8/C3 planning-unavailable fixture. The current
asynchronous checker returns unavailable through the actual runtime facade;
delete choices remain disabled without workbook identity/content/revision,
history or selection changes. Session availability publications retain the same
workbook. A real persisted-session host test retains the original no-save
assertion after flush. Original source, digest and both-layer mapping are archived
in workbook-delete-planning-retirement.json; the old case is removed.

Added unexpected-checker-error coverage: all choices expose the retryable
cellShiftPlanningFailed reason and a later successful request enables them
without document changes. An initial test incorrectly expected the listener-error
reporter to receive planning failures; inspection confirmed those are represented
in the read model, and the final test checks that explicit contract instead.

Both focused session cases, the host persistence case, and all 1,823 session
tests / 372 files pass. Session/app builds, root checks and git diff --check pass.
Logs: .tmp/delete916-focused-final.log, .tmp/delete916-host.log,
.tmp/delete916-session.log, .tmp/delete916-build.log,
.tmp/delete916-app-build.log and .tmp/delete916-check.log. No production or
performance changes. Remaining rich deletion, descriptor, persistence and the
explicit multi-table acceptance difference still require resolution; checkpoint892
remains latest full workspace/browser evidence.

### Increment 917 — rich deletion migration and protected-lane availability fix

Migrated both original 12x12 Grid/Audit up/left rich-lane cases. Preserves all
original cell bundles/comment IDs, border movement/removal, local rule IDs and
formula/anchor/ranges, named ranges and formula, cross-sheet formulas/rules,
calculated table column, Pivot source/report identity, chart identity/source,
hyperlinks, editable ranges, print area and trailing edge cells. Added exact
canonical undo/redo. Current fixture explicitly supplies canonical protection and
print defaults, creates the original Pivot source ID through document loading,
and sets the audit calculated-column formula through its current command.
Original source and helper digests/content are archived in
workbook-delete-rich-lane-retirement.json. Only the rich-success group is removed;
the old shared helper remains for remaining publication/persistence/boundary cases.

The original protected openly editable lane exposed a product bug: the session
availability read model refused to check local shifts when whole-axis insert/delete
permissions were false. The workbook already authorizes deletion from the complete
original editable lane and treats local insertion separately. Removed that
incorrect session prefilter; workbook checkCellShift now supplies authorization.
Six added row/column cases prove complete open lanes work with false axis
permissions, while locked/partial lanes still reject even with true permissions.
The existing context-menu test now checks denied deletion and overflowing insertion
separately from permitted local column insertion, matching workbook semantics.

The rich cases failed before the product fix and pass afterward. Initial fixture
loading also caught omitted canonical print defaults; those were supplied without
changing the original print area. Final full session suite passes all 1,829 tests /
373 files. All 48 relevant app DOM tests / three files, session/app builds, final
root checks and git diff --check pass. Logs: .tmp/delete917-reason.log (availability
failure), .tmp/delete917-focused-complete.log, .tmp/delete917-session.log (first
full run exposed stale context-menu assertion), .tmp/delete917-session-final.log,
.tmp/delete917-build-final.log, .tmp/delete917-app-build.log,
.tmp/delete917-app-focused.log and .tmp/delete917-check-final.log. Performance is
unchanged/deferred. Checkpoint892 remains latest full workspace/browser evidence;
this product change still needs inclusion in the next broad browser checkpoint.

### Increment 918 — compiled protected-lane regression and browser checkpoint

Added a compiled browser regression to the existing rich-clipboard scenarios.
Both up and left fixtures have a fully open editable lane and default false
whole-axis deletion permissions. The real context menu enables deletion, rich
cell contents move correctly, exact history restores both documents, and native
saved reload preserves the result. The focused run passes 50 assertions.

All compiled runtime-release groups then ran sequentially against the successful
increment 917 app build: 194 tests / 12 groups / 3,055 assertions pass, zero failures
and no retries. Root checks and git diff --check also pass. The before/after digest
of 3,593 source/config/test files is identical. Retained evidence is
workbook-browser-acceptance-918.json, .tmp/release918-protected.log,
.tmp/release918-browser.log, .tmp/release918-check.log,
.tmp/source918-before.json and .tmp/source918-after.json.

This is the latest browser checkpoint, covering recent product changes including
protected-lane availability. It is not a new full-workspace claim: checkpoint892
remains the latest full npm test evidence. No performance measurement or budget
change was made. Legacy retirement and remaining architecture, adapter and
behavior acceptance gates remain open.

### Increment 919 — rich deletion save/history retirement

Extracted increment917's complete current rich fixture and success assertions
into helpers/workbook-delete-rich-lane.ts, shared by the session cases and new
real host persistence tests. Both original up/left rich publication/save/history
cases now run through openPersistedWorkbookSession. They verify one publication
and save per deletion, retained selection and capture identity/data, hidden copy
outline, history depths, all rich-owner assertions, exact undo/redo documents and
saved reopen after deletion, undo and redo. Source/digest and precise mapping are
archived in workbook-delete-rich-history-retirement.json; both old cases and their
unused assertion-helper import are removed. The legacy helper remains for its
remaining boundary/failure consumers.

An initial helper extraction accidentally combined destructured field names;
focused tests caught the missing table and the extraction was corrected. Both
final session cases and both host cases pass. Full session suite after retirement:
1,827 tests / 373 files pass. Session/app builds, root checks and git diff --check
pass. Logs: .tmp/delete919-focused-final.log, .tmp/delete919-host-final.log,
.tmp/delete919-session.log, .tmp/delete919-build.log,
.tmp/delete919-app-build.log and .tmp/delete919-check.log.
No production or performance change. Browser checkpoint918 and full workspace
checkpoint892 remain the latest evidence at their respective scopes. Final
legacy retirement and acceptance gates remain open.

### Increment 920 — atomic deletion boundary retirement

Migrated both original up/left structured-boundary cases using the complete rich
fixture. The tests instrument actual current create/load runtime facades and
assert exactly one range.shiftCells submission with the original sheet, rectangle,
axis and delete operation. Old workbook/session entry imports throw; real
transaction behavior still executes. Added one revision/history-entry checks and
all current rich-owner success assertions. Removed the two old boundary cases,
the now-unreferenced expectDeleteCellsSuccess helper and its unused border/error
imports. Original source/helper content, digests and mapping are archived in
workbook-delete-boundary-retirement.json. The legacy fixture remains for its
persistence-failure cases; descriptor and multi-table cases also remain.

Both focused cases and all 1,827 session tests / 374 files pass. Session build,
root checks and git diff --check pass. Logs: .tmp/delete920-focused.log,
.tmp/delete920-session.log, .tmp/delete920-build.log and .tmp/delete920-check.log.
No production or performance change. Browser checkpoint918 and full-workspace
checkpoint892 remain latest evidence at those scopes; remaining retirement and
final acceptance gates are still open.

### Increment 921 — rich deletion save-failure retirement and old fixture removal

Migrated both original up/left rich save-failure cases to actual host persistence,
with added serialization-failure coverage. All four cases use the complete shared
current fixture. The current browser-owned asynchronous persistence contract
retains the completed edit/history/selection/clipboard after a save failure,
keeps prior stored bytes intact, reports an error, and retries the immutable
committed document without another workbook publication. Tests prove rich-owner
integrity, one storage attempt (zero for serialization failure), deduplicated
retry, exact saved reload, undo/redo and save/publication counts. This intentionally
replaces the old synchronous save-error rollback, consistent with earlier host
persistence migrations and the target architecture.

Removed both old failure cases and the now-unreferenced 385-line legacy fixture
helper; no createDeleteCellsHarness consumers remain. Original source/helper
content, digests and contract mapping are archived in
workbook-delete-save-failure-retirement.json. Only multi-table acceptance and
mutable-descriptor cases remain in the old deletion suite.

All four focused host cases, all 1,825 session tests / 374 files, and all 985 app
tests / 149 files pass. Session/app builds, root checks and git diff --check pass.
Logs: .tmp/delete921-host.log, .tmp/delete921-session.log,
.tmp/delete921-app.log, .tmp/delete921-build.log,
.tmp/delete921-app-build.log and .tmp/delete921-check.log.
No production/performance change. Browser checkpoint918 and full workspace
checkpoint892 remain latest evidence at those scopes; final cleanup and
acceptance gates remain open.

### Increment 922 — deletion descriptor snapshot retirement

Migrated both original changing/throwing-kind descriptor fixtures at the real
host persistence boundary. Retains the 6x6 A1 clipboard sentinel, B2 remove,
B3 shifted, D2 row sentinel and D3 wrong-row-source. A plain current deletion
command is submitted, then its kind/axis become changing or throwing accessors
and its operation changes. Execution still matches an independent current
range.shiftCells result exactly, publishes/saves once, preserves selection and
capture, hides the outline and creates one history entry. Added exact saved
reload and undo/redo. Two additional cases reject initially accessor-based
commands without reading getters, publishing or saving, matching the established
current plain-data command contract rather than preserving legacy accessor
support. Original source/digest and the explicit contract mapping are archived in
workbook-delete-descriptor-retirement.json; the old pair is removed.

Initial independent-execution comparison differed only in evaluation time/seed.
The test now fixes Date and Math.random inputs for both executions, preserving
comparison of every canonical field. All four final host cases and all 1,823
session tests / 374 files pass. Session/app builds, root checks and git diff --check
pass. Logs: .tmp/delete922-host-final.log, .tmp/delete922-session.log,
.tmp/delete922-build.log, .tmp/delete922-app-build.log and
.tmp/delete922-check.log. No production or performance change. Only the two
multi-table rejection cases remain in the old deletion suite; their acceptance
difference still needs disposition. Browser checkpoint918 and full workspace
checkpoint892 remain latest evidence at those scopes.

### Increment 923 — distinct table-context disposition and final delete suite retirement

Resolved increment914's acceptance difference explicitly: the current product
keeps the supported deletion instead of recreating the old shared-formula
representation limitation. Per-caller historical bindings preserve invalidation
in T and live semantics in U under the same logical rule. This is an intentional
behavior change, not rejection parity. The requirements matrix records that
rationale; broad adapter/source-retirement gates are not closed by this decision.

Two actual host tests retain the original 6x10 T/U First/Removed/Last headers,
single B3:H3 CF/custom-validation owner and C2:C3 left deletion. Preparation is
read-only and does not save. Deletion publishes/saves once, retains selection and
clipboard data, hides its outline and creates one history entry. Exact native
saved reopen and undo/redo preserve the document. After reopen, U's positive and
negative values drive formatting; false validation rejects without workbook,
history or saved-byte changes. The affected context retains established invalid
formula behavior. These complement increment914's per-context pre/post-load
consumer checks. Both host cases pass.

Archived the original final suite and its digest with the disposition in
workbook-delete-table-context-disposition.json and removed
packages/session/src/__tests__/delete-cells-invariants.test.ts. No legacy session
clipboard copy/cut/payload callers remain; obsolete producer retirement is next.
All 1,821 session tests / 373 files, session/app builds, root checks and
git diff --check pass. Logs: .tmp/delete923-host.log,
.tmp/delete923-session.log, .tmp/delete923-build.log,
.tmp/delete923-app-build.log and .tmp/delete923-check.log. No production or
performance change. Browser checkpoint918 and full workspace checkpoint892
remain latest evidence at those scopes; final acceptance is still incomplete.

### Increment 924 — obsolete clipboard producer and facet removal

After the last deletion consumers retired, removed clipboard-actions.ts,
clipboard-session.ts, conditional-format-clipboard.ts,
data-validation-clipboard.ts and data-validation-copy.ts: 889 lines of old
copy/cut/TSV/payload production and transitive rule capture/reanchoring. Removed
the ClipboardSessionFacet construction/property/interface/type exports from the
old session. Its remaining internal overlay-dismissal helper now performs the
same local state update directly, preserving remaining facet behavior until
those facets retire. Five legacy session facets remain. Current workbook
clipboard/session implementation and clipboard.ts compatibility wire utilities
are unchanged. Full pre-edit sources/digests and rationale are archived in
workbook-legacy-clipboard-producer-retirement.json.

Repository source search finds no imports/references to the deleted modules or
facet. All 1,821 session tests / 373 files, seven browser clipboard compatibility
tests / two files, session/app builds, root checks and git diff --check pass.
Logs: .tmp/clipboard924-session.log, .tmp/clipboard924-wire.log,
.tmp/clipboard924-build.log, .tmp/clipboard924-app-build.log and
.tmp/clipboard924-check.log. No performance tuning or threshold change.
Browser checkpoint918 and full workspace checkpoint892 remain latest evidence
at those scopes; legacy retirement and final architecture/adapter acceptance
remain incomplete.

### Increment 925 — obsolete structural facet removal

Removed the 194-line structural-session.ts after confirming no remaining facet
calls or public type consumers. Removed its construction, property, facet-map
entry and type exports from the old session. Current semantic shift commands,
preparation and availability read models are unchanged. Original insertion and
deletion coverage remains in current tests and retained migration archives; full
pre-edit source/digests are in workbook-legacy-structural-facet-retirement.json.
Four legacy session facets remain: PivotTables, selection, sheet objects and
sheets. Repository source search finds no removed structural API references.

All 1,821 session tests / 373 files, session/app builds, root checks and
git diff --check pass. Logs: .tmp/structural925-session.log,
.tmp/structural925-build.log, .tmp/structural925-app-build.log and
.tmp/structural925-check.log. No current product behavior or performance change.
Browser checkpoint918 and full workspace checkpoint892 remain latest evidence
at those scopes; final source retirement and architecture/adapter review remain
open.

### Increment 926 — Pivot field-list and Show Details retirement

Migrated two original sales Pivot cases: the field list uses resolved source
state, and Show Details extracts records only on command execution. Retains the
20x10 Region/Units/Sales East2/20 West3/30 source, A1:C3 selection, automatic
new-sheet report and C4 grand-total detail selection. Forwarding spies observe
the actual current source-read and record-materialization functions separately
from eligibility checks. The field-list read does not resolve source; menu
preparation does not extract records; command execution extracts exactly once.
All nine expected cells (header plus two records), bold header, selected new sheet,
and undo removal/redo value remain. Added one history entry and exact canonical
undo/redo checks. Original source/digest and mapping are archived in
workbook-pivot-details-retirement.json; both old cases are removed.

Both focused replacements and all 1,821 session tests / 374 files pass. A final
explicit nine-cell assertion also passes the focused rerun; final session build,
root checks and git diff --check pass. Logs: .tmp/pivot926-focused-final.log,
.tmp/pivot926-session.log, .tmp/pivot926-build-final.log and
.tmp/pivot926-check.log. No production or performance change. Remaining Pivot
cases still require migration; browser checkpoint918 and full workspace
checkpoint892 remain latest evidence at those scopes.

### Increment 927 — Pivot presentation retirement

Migrated the original grand-total visibility and style/banding cases to the
current session API. Preserved the 20x10 sales fixture, automatic new-sheet
report, all four total options, 3x4 to 3x3 output, A4 label removal/restoration,
retained grand-total aggregates, two history entries and repeated-command no-op.
Preserved the lightGreen defaults, three presets, four style options, mediumGreen
plus column banding, and undo/redo. Added exact canonical history restoration and
unchanged workbook/history checks for invalid mode and style. Current command
validation reports invalidPivotPresentation in place of legacy invalidCommand;
measure identity follows the generated current report. Full original source,
digest and assertion mapping are in workbook-pivot-presentation-retirement.json.
Both old cases are removed only after the replacements pass.

All 1,821 session tests / 375 files, the session build, root checks and git diff
--check pass. Logs: .tmp/pivot927-focused.log, .tmp/pivot927-session.log,
.tmp/pivot927-build.log and .tmp/pivot927-check.log. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain the latest
checks at those scopes. Remaining Pivot cases, legacy facets and broader product,
architecture and adapter acceptance remain open. Performance optimization remains
deferred under workbook-deferred-performance.md.

### Increment 928 — Pivot layouts and repeated labels

Migrated the two original layout/repeated-label cases with their 20x10
Region/City/Sales fixtures, automatic insertion and all original output checks:
3x4 tabular, 2x6 compact, 3x6 outline, Boston indent3, row labels, empty cells,
values20/10, hidden-label East/Cambridge coordinates and retained repeat setting
when compact layout makes the control ineffective. The focused regression caught
layout-option order drift; restored Compact/Outline/Tabular in the current
semantic read model. Exact canonical undo/redo and atomic invalid-input checks
are additional coverage. Current commands carry revisions, so freshly read
commands prove the original no-op while a stale descriptor is rejected explicitly.
Original source, digest and mapping are in workbook-pivot-layout-retirement.json;
both old cases are removed after replacement coverage passes.

All 1,821 session tests / 376 files, 31 Pivot DOM tests, session/app builds, root
checks and git diff --check pass. Logs: .tmp/pivot928-focused.log,
.tmp/pivot928-session.log, .tmp/pivot928-dom.log, .tmp/pivot928-build.log,
.tmp/pivot928-app-build.log and .tmp/pivot928-check.log. Bundle measurement is
4,297,888 raw / 1,109,346 gzip, 1,396 bytes over the unchanged gzip ceiling;
all other limits pass. Recorded in workbook-deferred-performance.md with
.tmp/pivot928-bundle.log; no optimization or budget changes. Browser checkpoint918
and full workspace checkpoint892 remain latest evidence at those scopes. Remaining
Pivot cases, legacy facets and broader product/architecture/adapter acceptance
remain open.

### Increment 929 — Pivot hierarchy controls

Migrated both original row/column hierarchy cases with their 20x10 sales fixtures,
automatic new-sheet insertion and Year/Quarter descriptor moves. Preserved every
original expanded/collapsed dimension, member label/axis/identity and command,
text/blank/numeric output, refresh from20 to25 producing total35, stable member
identity and collapsed settings after refresh, A5/E1 collision rejection and
successful expansion after clearing the blocker, plus missing-member and
wrong-axis rejection. Current semantic member read models replace the old grid
overlay read model; renderer remains responsible for placement. Revision guards
are explicit: stale descriptors reject, no-op uses the current revision and
expansion retries reread after cell edits. Exact canonical history and unchanged
workbook/history on rejected commands strengthen the original coverage. Full
source/digest and mapping are in workbook-pivot-hierarchy-retirement.json; both
old cases are removed.

All 1,821 session tests / 377 files, session build, root checks and git diff
--check pass. Logs: .tmp/pivot929-focused.log, .tmp/pivot929-session.log,
.tmp/pivot929-build.log and .tmp/pivot929-check.log. The full session run includes
the final explicit invalidPivotMember assertions. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain latest
at those scopes. Remaining Pivot cases, legacy facets and broader product,
architecture and adapter acceptance remain open.

### Increment 930 — Pivot subtotals and no-data axis items

Migrated the original subtotal and filtered-out-item cases with the original
20x10 Region/City/Sales and Region/Channel/Sales fixtures, automatic insertion,
Online filter, exact label/value/blank output and settings. Subtotals retain
3x6 output with East20/West30 totals. Restored West has a blank amount while
East10, North30 and Grand Total40 remain. Repeated commands are no-ops; moving
Region to filters clears the axis-only setting and rejects subsequent axis edits.
Invalid subtotal mode rejects through current validation. Added exact canonical
undo/redo and unchanged workbook/history on rejected commands. Full source,
digest and mapping are in workbook-pivot-axis-options-retirement.json; both old
cases are removed after replacements pass.

All 1,821 session tests / 378 files pass. The build identified a missing test-side
command discriminant guard, which is now explicit; final focused tests and session
build pass, along with root checks and git diff --check. Logs:
.tmp/pivot930-session.log, .tmp/pivot930-focused-final.log,
.tmp/pivot930-build-final.log and .tmp/pivot930-check.log. No production or
performance change. Browser checkpoint918 and full workspace checkpoint892 remain
latest at those scopes. Remaining Pivot cases, legacy facets and broader product,
architecture and adapter acceptance remain open.

### Increment 931 — Pivot creation ownership

Migrated all four original table-source, new-sheet history, existing-sheet history
and invalid/colliding destination cases. Preserved the 20x10 sales fixture and
A1:C3 selection, containing table label/column identities, manual source policy
and revision1, unchanged source-range no-op, one history entry, owner/source/sheet
removal and restoration, existing $E$1 anchor/selection and generated G2=20.
Added exact canonical undo/redo and source selection restoration. A0, empty anchor,
missing sheet and empty-report creation at A1 reject with no workbook, selection
or history change; collision identifies the source as the blocker. Current command
codes and generated IDs replace legacy envelopes/identity literals. Full original
source, digest and mapping are in workbook-pivot-creation-retirement.json; all four
old cases are removed after replacement coverage passes.

All 1,821 session tests / 379 files, session build, root checks and git diff
--check pass. Logs: .tmp/pivot931-focused.log, .tmp/pivot931-session.log,
.tmp/pivot931-build.log and .tmp/pivot931-check.log. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain latest at
those scopes. Remaining Pivot cases, legacy facets and broader product,
architecture and adapter acceptance remain open.

### Increment 932 — Pivot move and duplicate ownership

Migrated all four original move, duplicate and failure/no-op cases. Preserved the
sales fixture, E6 move, A6 duplication, retained result revision1, generated values,
destination selection, one history entry per operation, shared source and owner
removal/restoration. Current semantic descriptors retain destination validation;
cell/Pivot collisions and invalid anchors/sheets leave workbook/history unchanged.
Result revision is checked in current retained results. Source edits now add their
own session history entry rather than bypassing the session.

Explicit behavior disposition: the old duplicate case copied retained value20 but
expected redo to recapture25. The replacement requires exact redo/value20 and then
explicit refresh/value25, preserving manual refresh semantics. This is a documented
correction, not identical assertion parity; see the requirements disposition and
workbook-pivot-placement-retirement.json for full original source/digest/mapping.
All four old cases are removed after replacement coverage passes.

All 1,821 session tests / 380 files, session build, root checks and git diff
--check pass. Logs: .tmp/pivot932-focused.log, .tmp/pivot932-session.log,
.tmp/pivot932-build.log and .tmp/pivot932-check.log. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain latest at
those scopes. Remaining Pivot cases, legacy facets and broader acceptance remain
open.

### Increment 933 — Pivot source replacement

Migrated the three original source-change cases with the 20x10 sales fixture and
reordered E1:G4 Sales/Region/Units records. Preserved field identities by name,
source/result revision transitions, axis/measure placement, East12/120 and total
18/180, source location, and undo values2/20. Added exact canonical undo/redo.
Automatic refresh remains onSourceChange in both durable source and retained
computation snapshot; changing E2 from40 to50 yields East130 automatically. These
observable policy guarantees replace the legacy resolver spy's transient candidate
IDs. Invalid/missing/empty sources and incompatible E1:F3 leave original source,
results, values and history unchanged; resubmitting A1:C3 is a no-op. Current
semantic source settings replace the legacy formatted source-label string.
Full original source/digest and explicit mapping are archived in
workbook-pivot-source-change-retirement.json; all three old cases are removed.

All 1,821 session tests / 381 files, session build, root checks and git diff
--check pass. Logs: .tmp/pivot933-focused.log, .tmp/pivot933-session.log,
.tmp/pivot933-build.log and .tmp/pivot933-check.log. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain latest at
those scopes. Remaining Pivot cases, legacy facets and broader acceptance remain
open.

### Increment 934 — Pivot refresh and last-source deletion

Migrated the original contextual refresh/delete and refresh-all/policy cases with
the 20x10 sales fixture. Preserved manual result20 until explicit refresh25,
source/result revisions2, last-source cleanup, null editor after deletion,
undo restoration of owners/revisions/value25 and redo deletion. Invalid and
missing-owner commands leave workbook/history unchanged. Automatic policy remains
undoable, source edit25 refreshes, switching to manual holds25 on edit27, and
Refresh All yields27/revision3. Current toggle descriptors replace separate legacy
policy commands.

Explicit Refresh and Refresh All are each undoable in the current session;
the original expected no history entry. The replacement proves exact prior/refreshed
documents across undo/redo. This intentional difference is recorded in requirements
and workbook-pivot-refresh-delete-retirement.json with full original source/digest;
it is not claimed as identical assertion parity. Both old cases are removed.

All 1,821 session tests / 382 files, session build, root checks and git diff
--check pass. Logs: .tmp/pivot934-focused.log, .tmp/pivot934-session.log,
.tmp/pivot934-build.log and .tmp/pivot934-check.log. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain latest at
those scopes. Remaining Pivot cases, legacy facets and broader acceptance remain
open.

### Increment 935 — Asynchronous Pivot dispatch

Migrated the original async Refresh All and retained-source field-preparation
cases with their 20x10 sales fixture. A gated forwarding executor computes actual
results while holding completion. Both cases prove one execution, unchanged
workbook/history/result revision while pending, then committed completion and
next result revision. Refresh All publishes25; removing Sales retains Units2 and
removes the Sales projection. A forwarding preparePivotSource spy and exact
sourceSnapshot comparison prove field editing does not recapture source. Pending
command cleanup and exact canonical undo/redo are additional checks. Current
asynchronous scheduling replaces incidental legacy synchronous field dispatch;
explicit refresh history follows the increment934 disposition. Full original
source/digest and mapping are archived in workbook-pivot-async-dispatch-retirement.json;
both old cases are removed.

All 1,821 session tests / 383 files, session build, root checks and git diff
--check pass. Logs: .tmp/pivot935-focused.log, .tmp/pivot935-session.log,
.tmp/pivot935-build.log and .tmp/pivot935-check.log. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain latest at
those scopes. Remaining Pivot interleavings, legacy facets and broader acceptance
remain open.

### Increment 936 — Automatic refresh cancellation and exposed ordering gap

Migrated the original automatic-computation cancellation case with the 20x10 sales
fixture. Held source25 work reports pending1, executor cancellation occurs once,
pending clears, exact workbook/history remain unchanged and late output cannot
publish. Current automatic refresh is atomic with the source edit, so cancellation
also preserves original source20; this intentional difference from the legacy
independent refresh is recorded in workbook-pivot-automatic-cancel-retirement.json
with full original source/digest. Only this old case is removed.

The adjacent field-priority reproduction exposed an open session ordering gap:
executeBackground waits behind an unresolved foreground source transaction, so
the field edit never reaches a second executor. The old priority case remains.
Full reproduction and next requirements are in workbook-pivot-session-ordering-gap.json
and the requirements ledger. Initial failed probe also hit a queued-command disposal
rejection during cleanup; the repair must settle pending promises explicitly.

All 1,821 retained session tests / 384 files, session build, root checks and git
diff --check pass. Logs: .tmp/pivot936-session.log, .tmp/pivot936-build.log and
.tmp/pivot936-check.log. The initial failing probe is .tmp/pivot936-focused.log;
it is evidence of the open gap, not a passing check. No production or performance
change. Browser checkpoint918 and full workspace checkpoint892 remain latest at
those scopes. Resolving this ordering gap is the next product-correctness step;
remaining legacy facets and broader acceptance are still open.

### Increment 937 — Session field dispatch repair

Added an explicit concurrent command-owner path for session.editPivotField.
Submission-start ordering is separate from foreground completion ordering, allowing
field computation during a pending automatic-source transaction. Ordinary foreground
edits stay serialized; queued foreground edits are not bypassed, and undo/redo/clear
remain barriers. Existing executeBackground semantics remain unchanged, including
explicit Refresh behind automatic source edits. Initial broad use of concurrent
dispatch failed the existing refresh-order regressions and was narrowed accordingly.

Field-first publication cancels/replans obsolete source work and both edits retain
two exact history entries. Source-first publication retains stale-owner rejection;
a fresh field descriptor succeeds. Both completion orders and late output are
covered, along with cancellation. The original legacy unconditional field-priority
case remains live: dispatch starvation is repaired, but full original priority
behavior is not claimed. No legacy case is removed in this increment.

Final checks pass: 1,829 session tests / 385 files, 991 app tests / 151 files,
session/app builds, root checks and git diff --check. Focused owner, interleaving
and existing Refresh-order tests pass (11 cases). A full app run exposed a UI test
race: it changed the named-range filter while the rename promise still disabled
the containing fieldset. The test now waits for that actual enabled state;
all original assertions remain. The final full app run passes. Logs:
.tmp/pivot937-focused-final.log, .tmp/pivot937-session-final.log,
.tmp/pivot937-app-verified.log, .tmp/pivot937-build-final.log,
.tmp/pivot937-app-build-verified.log and .tmp/pivot937-check-verified.log.
Earlier failing runs are retained as diagnostic evidence.

Bundle measurement is 4,298,366 raw / 1,109,463 gzip: 1,513 bytes over the unchanged
gzip ceiling, with all other limits passing. Recorded in the deferred-performance
ledger from .tmp/pivot937-bundle-final.log; no optimization or budget changes.
Browser checkpoint918 and full workspace checkpoint892 remain latest at those
scopes. The broader priority behavior and other acceptance/retirement work remain
open.

### Increment 938 — Concurrent Pivot history capacity

Migrated the original worker-backed field atomicity and concurrent history-capacity
cases. The existing gated removeSales replacement now explicitly checks two measures
while pending and after undo, preserving the original atomicity assertions without
another duplicate fixture. The capacity replacement retains the original 30x14
sales fixture, second shared-source report at G1, fifty alternating off/rowsOnly
edits and two held off commands. It tests both original and reverse completion
orders, unchanged state while both compute, intermediate report values, separate
publications, pending cleanup and a capped50 history stack. Exact intermediate,
initial and final canonical documents across two undo/redo operations and explicit
48/2-to50/0 depths strengthen the original assertions.

Full original source/digest and mappings are archived in
workbook-pivot-history-capacity-retirement.json; both old cases are removed.
All 1,829 session tests / 386 files, session build, root checks and git diff
--check pass. Logs: .tmp/pivot938-focused.log, .tmp/pivot938-session.log,
.tmp/pivot938-build.log and .tmp/pivot938-check.log. No production or performance
change. Full app evidence remains increment937 (991/151), browser checkpoint918
and full workspace checkpoint892 remain latest at their scopes. The original
source-first field-priority case and broader acceptance remain open.

### Increment 939 — Field cancellation and rename interleaving

Migrated the original held Sales-removal cancellation and intervening rename cases
with the 20x10 sales fixture. Cancellation reaches the executor exactly once,
returns the current canceled rejection, clears pending state and preserves both
measures plus exact document/history after late completion. A fresh retry succeeds
as one entry with exact undo/redo. Current retained-owner validation safely keeps
an independent rename and completed field edit; their two exact history entries
restore both intermediate and original documents. A companion conflicting-definition
case rejects stale without changing the intervening document/history.

The rename result intentionally differs from legacy blanket staleComputation;
no runtime guards were relaxed. This is documented in requirements and
workbook-pivot-field-cancel-retirement.json with full original source/digest.
Both old cases are removed. All 1,830 session tests / 387 files, session build,
root checks and git diff --check pass. Logs: .tmp/pivot939-focused.log,
.tmp/pivot939-session.log, .tmp/pivot939-build.log and .tmp/pivot939-check.log.
No production or performance change. Full app evidence remains increment937
(991/151), browser checkpoint918 and full workspace checkpoint892 remain latest
at their scopes. Source-first priority and remaining acceptance are still open.

### Increment 940 — Queue rapid semantic Pivot edits

A per-report session queue now preserves rapid field, measure and presentation
commands in submission order, rebasing successors only across the lane's own
completed publications. Owned command capture and initial revision validation
remain mandatory; external publications retain stale rejection. Undo/redo, clear,
cancel and disposal invalidate queued successors. Existing runtime guards and
independent-report concurrency remain intact.

Migrated the original rapid Sales removal/Units average and five-command
presentation cases with the original 20x10 sales fixture. Five replacement cases
cover cumulative definitions, one history entry per edit, exact full-sequence
undo/redo, cancellation, undo while pending and an external rename that permits
the independent first edit but blocks successor rebasing. Full original source,
digest and mappings are in workbook-pivot-queued-edits-retirement.json; the two
legacy cases are removed.

All 1,833 session tests / 388 files, 31 Pivot DOM tests, session/app builds and
root checks pass. The DOM measure-settings test now waits for the panel to become
interactive after each successful Apply before entering the next edit; workbook
publication precedes the panel's pending-state cleanup. All original assertions
remain. Evidence: .tmp/pivot940-focused.log, .tmp/pivot940-session.log,
.tmp/pivot940-dom-verified.log, .tmp/pivot940-build.log,
.tmp/pivot940-app-build.log and .tmp/pivot940-check.log. Earlier DOM failures
remain diagnostic evidence.

Bundle measurement is 4,299,658 raw / 1,109,891 gzip: 1,941 bytes over the unchanged
gzip ceiling. Other limits pass, with 342 raw bytes of headroom. The deferred
performance ledger records .tmp/pivot940-bundle.log; no optimization or budget
change was made. Full app checkpoint937, browser checkpoint918 and full workspace
checkpoint892 remain latest at their scopes. The source-first priority case,
remaining legacy cleanup and broader acceptance are still open.

### Increment 941 — Worker hierarchy and contextual refresh

Migrated three legacy cases with their original 20x10 hierarchy/sales fixtures.
The gated hierarchy collapse verifies the executor receives the collapsed member
while the published definition, report and history stay unchanged; completion
publishes one entry with exact undo/redo and the expected smaller layout and total.
The contextual duplicate refresh retains the A6 placement and shared source, updates
both Sales values from20 to25 and report/source revisions from1 to2, and restores
both reports/source together through exact undo/redo. The collision fixture keeps
the East aggregate5 and A4 blocker, exact workbook/history and no pending work.

The contextual refresh history difference follows increment934: successful
explicit refresh creates one undo entry. Normal source/blocker writes also create
history entries instead of bypassing the session; rejected refresh creates none.
The current pivotCollision rejection replaces the old refreshFailed wrapper.
Full original source, digest, exact removed declarations and mapping are archived
in workbook-pivot-contextual-refresh-retirement.json. Archive integrity and exact
three-case removal were independently verified.

After removal, all 1,833 session tests / 389 files, session build, root checks and
git diff --check pass. Logs: .tmp/pivot941-session.log,
.tmp/pivot941-build-final.log and .tmp/pivot941-check.log. The pre-removal run
(.tmp/pivot941-focused.log) also passed all 1,836 tests including old and new cases.
No production or performance changes. Latest UI evidence remains increment940's
31 Pivot cases, full app937, browser918 and full workspace892. Remaining legacy
cleanup, the source-first priority gap and broader acceptance stay open.

### Increment 942 — Complete field-editing sequence

Migrated the original 20x10 sales-fixture sequence: move Region from Rows to
Columns, reorder Sales before Units, set Average of Sales (total25), add/remove
Region's report filter, move Units from Values to Rows, and remove the final Sales
measure. Current area read models preserve field membership and enabled add
choices; current measure controls provide aggregation descriptors. The filter's
stable id is additional current metadata; the original semantic match is retained.

Every one of the seven commands creates one history entry and passes exact whole
canonical document undo/redo. The complete sequence additionally restores every
intermediate document in reverse and forward order. Full original source, digest,
removed declaration and mapping are in workbook-pivot-field-sequence-retirement.json.
The legacy declaration is removed; no production behavior changed.

All 1,833 session tests / 390 files, session build, root checks and git diff --check
pass. Evidence: .tmp/pivot942-focused-final.log, .tmp/pivot942-session.log,
.tmp/pivot942-build.log and .tmp/pivot942-check.log. Initial replacement failure
was an overly exact filter-object assertion that omitted its stable id; the final
assertion preserves the original matchObject semantics. No performance work.
Remaining field/filter/grouping migration, source-first priority and broader
acceptance stay open. UI/browser/full-workspace evidence remains at prior scopes.

### Increment 943 — Pivot sorting and reference cleanup

Migrated original20x10 sales-fixture sorting and sort-rule pruning cases. Label
descending preserves West/East; Sales ascending preserves East/West and its exact
measure reference. Reset restores source order. A fresh identical command is
unchanged without history; an old descriptor rejects as stale. Sorting the non-axis
Units field or a missing measure rejects without publication. Removing Sales
prunes its value sort; moving Region to Filters prunes its label sort. Exact
whole-document undo/redo now covers both sort editing and reference cleanup.

Full original source, digest, removed declarations and mappings are archived in
workbook-pivot-sort-retirement.json; both legacy cases are removed. Current sort
keys and rejection codes retain current API vocabulary. Current measure choices
list ascending before descending, consistently with label choices, whereas the
legacy menu reversed measure directions; both options and captions are preserved.
This presentation difference is explicit in the archive, not hidden by matching
only a subset. No production change was needed.

All 1,833 session tests / 391 files, session build, root checks and git diff --check
pass. Evidence: .tmp/pivot943-session.log, .tmp/pivot943-focused-final.log,
.tmp/pivot943-build-final.log and .tmp/pivot943-check.log. The initial type build
caught the replacement test spreading a command union into invalid-target cases;
the final test explicitly narrows the command kind before those assertions.
Performance optimization stays deferred; remaining legacy migration, source-first
field priority and broader acceptance stay open.

### Increment 944 — Axis member filtering

Migrated the original20x10 sales fixture through current header and opened-menu
read models. East/West retain count1 and stable keys. West selection creates only
an axisItems filter, displays West then Grand Total, and marks the header filtered.
A fresh identical selection is unchanged; the stale original descriptor rejects.
Rows-to-Columns preserves West selection and filtered header; Columns-to-Filters
leaves only the report items filter. Exact intermediate documents and full
three-command undo/redo strengthen the original history assertions.

Original source/digest, declaration and mapping are archived in
workbook-pivot-axis-members-retirement.json; the legacy case is removed. The
interrupted validation processes were resumed by their existing handles and all
finished successfully: 1,833 session tests / 392 files, session build and root
checks. Evidence: .tmp/pivot944-focused.log, .tmp/pivot944-session.log,
.tmp/pivot944-build.log and .tmp/pivot944-check.log. No production/performance
change. Remaining filters, legacy cleanup and broader acceptance stay open.

### Increment 945 — Label filters and normalization repair

Migrated the original20x10 North/Northeast/South and East/West fixtures. The spaced
` n ` beginsWith case exposed missing current-session normalization: authored
spaces prevented the original match. Session now stores edit.value.trim(), matching
legacy behavior while retaining whitespace-only rejection. The replacement checks
North/Northeast with total40, subsequent Sales descending Northeast/North, active
header/menu filter and sort state, unchanged repeated input, clear preserving sort,
blank/non-axis rejection and exact intermediate undo/redo. EqualsEast survives
Rows-to-Columns and is pruned on moving to report Filters, also with exact history.

Full original source/digest, both removed declarations, mapping and the production
repair are archived in workbook-pivot-label-filter-retirement.json. Current untouched
operator default equals (legacy contains) and invalidPivotAxisFilter vocabulary
are explicit dispositions; all submitted operators and original results remain.

All 1,833 session tests / 393 files, seven focused filter cases, three Pivot
field-overlay DOM cases, session build, root checks and git diff --check pass.
Evidence: .tmp/pivot945-focused-final.log, .tmp/pivot945-session.log,
.tmp/pivot945-dom.log, .tmp/pivot945-build.log and .tmp/pivot945-check.log.
The initial failing normalization regression remains in .tmp/pivot945-focused.log.
No performance optimization. Remaining value/rank filters, legacy cleanup,
source-first priority and broader acceptance remain open.

### Increment 946 — Value filters and measure cleanup

Migrated original20x10 North/Northeast/South and East/West fixtures. Sales>25 stores
numeric25 and displays Northeast/South/GrandTotal130. Menu/header state reflects
the active filter; equivalent25.0 is unchanged without history. Label contains th
composes with the value rule and clear-all removes both. Invalid numeric text,
missing measure and reversed between bounds reject without changing workbook or
history. Sales>=20 survives Rows-to-Columns and is pruned when Sales is removed.
Exact intermediate and full-sequence document undo/redo strengthens both cases.

Full original source/digest, two removed declarations and mappings are archived
in workbook-pivot-value-filter-retirement.json. Current menu/header APIs and
invalidPivotAxisFilter vocabulary replace their legacy equivalents; fresh guarded
descriptors preserve no-op checks. No production behavior changed.

All 1,833 session tests / 394 files, session build, root checks and git diff --check
pass. Evidence: .tmp/pivot946-focused.log, .tmp/pivot946-session.log,
.tmp/pivot946-build.log and .tmp/pivot946-check.log. Performance optimization
remains deferred. Rank filters, other remaining legacy migration, source-first
priority and broader acceptance remain open.

### Increment 947 — Rank filters and authoring bound repair

Migrated original20x10 Top2 and Bottom1 scenarios. Top2 preserves Northeast/South/
GrandTotal130, active header/menu state and unchanged02 normalization. Bottom1
keeps East, survives Rows-to-Columns, prunes on Sales removal, restores on undo,
and prunes again when the restored axis moves to report Filters. Exact intermediate
and branched history now verifies the full documents in both directions.

The original1001 rejection exposed a missing current-session upper bound. Restored
the existing1–1000 authoring limit and verified1000 accepted plus1001, zero,
fractional and missing-measure inputs rejected without publication/history. No
rank computation algorithm changed; existing source-order exact-count tie coverage
in pivot aggregate.test.ts was inspected. Current read-model draft count is a
string while authored count remains numeric; rejection vocabulary is
invalidPivotAxisFilter. Full original source/digest, removed declarations and
mapping are in workbook-pivot-rank-filter-retirement.json.

All 1,833 session tests / 395 files, seven focused filter tests, three Pivot field
DOM cases, session build, root checks and git diff --check pass. Evidence:
.tmp/pivot947-focused-final.log, .tmp/pivot947-session.log, .tmp/pivot947-dom.log,
.tmp/pivot947-build.log and .tmp/pivot947-check.log. Initial upper-bound regression
failure remains in .tmp/pivot947-focused.log. Performance optimization stays
deferred; remaining field/grouping migration, source-first priority and broader
acceptance remain open.

### Increment 948 — Exact field placement and repeated instances

Migrated the original20x10 sales fixtures for index-zero insertion/movement and
independent repeated measures. Additional Sales precedes Units/originalSales;
undo then moving originalSales to Rows produces Sales/Region with only Units in
Values. Both create one history entry; negative index rejects unchanged. Repeated
Sales gets a distinct stable id and Sum of Sales2 caption. Case-insensitive duplicate
caption rejects; Sales Copy/0.00 and Count affect only the duplicate. Refresh after
source20-to40 preserves identities and yields original40/duplicate1.

Every intermediate canonical document is restored through undo/redo. Current
source edits and explicit refresh have separate history entries, unlike legacy
engine bypass; this follows the prior explicit-refresh disposition. Full original
source/digest, removed declarations and mapping are archived in
workbook-pivot-field-instances-retirement.json. Two old cases removed; no production
change. Stable relationships replace legacy generated-ID spelling in assertions.

All 1,833 session tests / 396 files, session build, root checks and git diff --check
pass. Logs: .tmp/pivot948-focused.log, .tmp/pivot948-session.log,
.tmp/pivot948-build.log and .tmp/pivot948-check.log. Remaining caption/calculation/
grouping migration, source-first priority and broader acceptance remain open.
Performance optimization remains deferred.

### Increment 949 — Measure captions and atomic format validation

Migrated three original20x10 sales cases: generated caption uniqueness through
repeated measure/aggregation changes, custom caption validation/preservation, and
atomic caption/format settings. Captions progress Average of Sales, Sum of Sales2,
Sum of Sales3 without losing measure identity; trimmed Net Sales persists across
Average and no-ops on equivalent input. Exact intermediate document history added.

The original oversized-format case exposed missing current validation. Session
now trims patterns and rejects normalized length above255 before publishing either
caption or format. Blank/null clears the override; undefined keeps current partial
patch semantics. The panel maps invalidPivotMeasureFormat to the existing localized
message, with a workspace DOM regression proving no caption/history publication.
Full original source/digest and mappings are archived in
workbook-pivot-measure-settings-retirement.json; all three old cases removed.

All 1,833 session tests / 397 files, 11 focused measure cases, 32 Pivot workspace
DOM cases, session/app builds, root checks and git diff --check pass. Logs:
.tmp/pivot949-focused-final.log, .tmp/pivot949-session.log,
.tmp/pivot949-dom-final.log, .tmp/pivot949-build.log,
.tmp/pivot949-app-build.log and .tmp/pivot949-check.log. Initial regression and
UI-test selector failures are retained in their original logs.

Bundle measurement is4,299,821 raw/1,109,936 gzip,1,986 bytes over the unchanged
gzip ceiling; other limits pass with179 raw bytes headroom. Deferred-performance
ledger updated from .tmp/pivot949-bundle.log; no optimization or budget change.
Remaining calculations/grouping migration, source-first priority and broader
acceptance stay open.

### Increment 950 — Repeated-measure percentage calculations

Migrated the original20x10 East2/20 West3/30 fixture through all five percentage
modes on a duplicate Sales measure. GrandTotal and ColumnTotal preserve.4/.6/1;
RowTotal preserves1/1/1; ParentRow preserves.4/.6; ParentColumn preserves1/1.
The original Sales value remains20. Authored captions/calculation definitions and
absence of explicit format match; generated cells expose the automatic0.00% format.
Every edit creates one history entry. Exact intermediate canonical documents,
calculated values on undo/redo and duplicate creation restoration are now checked.

Full original source/digest, removed declaration and mapping are archived in
workbook-pivot-percent-retirement.json. Current explicitnull clears an override;
effective automatic format comes from generated cells rather than legacy settings
commands. No production change. All 1,833 session tests / 398 files, session build,
root checks and git diff --check pass. Logs: .tmp/pivot950-focused.log,
.tmp/pivot950-session.log, .tmp/pivot950-build.log and .tmp/pivot950-check.log.
Base-field calculations, grouping, remaining legacy cleanup, source-first priority
and broader acceptance stay open. Performance optimization remains deferred.

### Increment 951 — Base-field differences, totals and ranks

Migrated the original20x10 sales fixture through all seven base-field calculation
steps: previous difference null/10/null, explicitEast0/10, percentage difference
null/.5/null, running20/50/50, percentage running.4/1/1, ascendingrank1/2/null,
and descendingrank2/1/null. Region and East/West read models, explicit East command,
selected relative/explicit item, caption, calculation and automatic format are
checked. Original Sales remains20. Exact intermediate canonical document history
and every expected calculated value now survive full undo/redo.

Current opened controls enumerate members only when the selected mode needs a base
item; normal/running/rank modes omit the legacy irrelevant previous selection.
Difference-mode item choices remain covered. Full original source/digest,
declaration and mapping are in workbook-pivot-base-calculation-retirement.json;
the legacy case is removed. No production change.

All 1,833 session tests / 399 files, session build, root checks and git diff --check
pass. Logs: .tmp/pivot951-focused.log, .tmp/pivot951-session.log,
.tmp/pivot951-build.log and .tmp/pivot951-check.log. Formula-backed dates,
grouping, remaining legacy cleanup, source-first priority and broader acceptance
remain open. Performance optimization stays deferred.

### Increment 952 — Formula-backed date source semantics

Migrated the original20x10 six-column fixture with A2=F2/A3=F3, raw ISO dates,
yyyy-mm-dd formatting, ymd setting and A1:E3 selection excluding RawDate. Source
cells retain formula provenance; insertion fields retain date/text/text/number/
number kinds. Automatic Values contains only Units/Sales, generated date labels
retain temporal/date provenance, and moving Date to report Filters exposes the
original2026-01-01/02 labels with count1. Exact creation/move documents now survive
full undo/redo. Current kind-based suitability replaces legacy isNumeric/defaultAreas
metadata without changing placement.

Full original source/digest and mapping are archived in
workbook-pivot-formula-dates-retirement.json; the legacy case is removed. No
production change. All 1,833 session tests / 400 files, session build, root checks
and git diff --check pass. Logs: .tmp/pivot952-focused.log,
.tmp/pivot952-session.log, .tmp/pivot952-build.log and .tmp/pivot952-check.log.
Grouping, remaining legacy cleanup, source-first priority and broader acceptance
stay open. Performance optimization remains deferred.

### Increment 953 — Numeric interval grouping

Migrated the original20x10 eight-record Amount/Sales fixture. Opened controls
preserve defaults -5/35/5; explicit0/30/10 yields <0,0–<10,10–<20,20–30,>30
with exact numeric rule and AmountGroups metadata. Effective grouped sort and
calculation targets are verified. RunningTotal uses the grouped field; reversed
bounds reject unchanged. Difference from the explicit zero bucket is cleared when
grouping is removed. Exact intermediate and branched document undo/redo added.

Defaults and base members come from the current opened read models; selecting
Difference before its base item introduces an explicit intermediate command, which
is included in exact history checks. Full original source/digest, removed case and
mapping are archived in workbook-pivot-numeric-interval-retirement.json.
No production change. All 1,833 session tests / 401 files, session build, root
checks and git diff --check pass. Logs: .tmp/pivot953-focused.log,
.tmp/pivot953-session.log, .tmp/pivot953-build.log and .tmp/pivot953-check.log.
Other grouping, remaining legacy cleanup, source-first priority and broader
acceptance stay open. Performance optimization remains deferred.

### Increment 954 — Preserve unrelated grouped-axis features

Migrated the original20x10 sales fixture: Units numeric grouping0/5/1 with effective
label-descending sort, automatic subtotal, show-items-with-no-data, label contains2
and Sales running total. Removing Region preserves the exact grouping and each
associated rule/calculation. The replacement also verifies current control snapshots,
one removal history entry and exact whole-document undo/redo.

Full original source/digest, removed case and mapping are archived in
workbook-pivot-grouped-axis-retirement.json. Removed the newly unused legacy
getPivotNumericGroupingFieldId import after the build identified it. No production
change. All 1,833 session tests / 402 files, final session build, root checks and
git diff --check pass. Logs: .tmp/pivot954-focused.log,
.tmp/pivot954-session.log, .tmp/pivot954-build-final.log and
.tmp/pivot954-check.log. Manual/date grouping, remaining legacy cleanup,
source-first priority and broader acceptance stay open. Performance optimization
remains deferred.

### Increment 955 — Grid-selected manual grouping

Migrated the original20x10 East10/North20/South30/West40 fixture through public
context-menu grouping commands. Selecting East/North creates Group1 with total30;
axis filtering selects its stable group value, clear restores members. Unchanged
rename no-ops, West conflicts reject, and Territories/Atlantic renaming preserves
member identity/value. DifferenceFrom Atlantic then grid-selected Ungroup removes
the grouping and dependent calculation and restores all four original members.
Exact every-intermediate document undo/redo added, including the explicit current
Difference-mode command before selecting its base item.

Full original source/digest, mapping and removed declarations/imports are archived
in workbook-pivot-selected-group-retirement.json. Initial replacement attempted a
nonexported helper; final coverage uses the public context-menu read model directly.
No production change. All 1,833 session tests / 403 files, session build, root checks
and git diff --check pass. Logs: .tmp/pivot955-focused-final.log,
.tmp/pivot955-session.log, .tmp/pivot955-build.log and .tmp/pivot955-check.log.
Date grouping, remaining legacy cleanup, source-first priority and broader
acceptance remain open. Performance optimization stays deferred.

### Increment 956 — Calendar grouping and effective base fields

Migrated the original20x10 numeric-date-serial fixture for2024 January/March and
2025 January/April. Preserved initial preset levels/order, yearsQuartersMonths
rule, derived Years/Quarters/Months fields and exact year/quarter trees. Composite
source Date has no axis-sort model; effective calendar levels are calculation base
fields. Sales grouping rejects without mutation. Selecting January as difference
base, clearing grouping, regrouping and moving Date to Filters preserve original
cleanup rules. Exact every-intermediate document undo/redo added.

Full original source/digest, removed declaration/imports and mapping are in
workbook-pivot-calendar-retirement.json. Current opened controls add a Difference/
month command before January enumeration; that intermediate state is included in
history. Removed unused legacy date imports. No production change. All 1,833
session tests / 404 files, session build, root checks and git diff --check pass.
Logs: .tmp/pivot956-focused.log, .tmp/pivot956-session.log,
.tmp/pivot956-build.log and .tmp/pivot956-check.log. Remaining legacy read models,
selection/creation cases, source-first priority and broader acceptance remain open.
Performance optimization stays deferred.

### Increment 957 — Retained filter schema labels

Migrated the original20x10 sales fixture with a Region report filter. Renaming the
source header to Area leaves field-list, grid-header and opened-menu labels at
Region until explicit refresh; then all become Area with unchanged East/West members
and field identity. A forwarding spy on actual preparePivotSource proves these
reads do not prepare source data while refresh does. Exact source-write/refresh
undo/redo restores both schemas and all canonical document state.

Full original source/digest, removed declaration and mapping are archived in
workbook-pivot-retained-label-retirement.json. The original multi-window grid case
remains live: its responsibilities now span session and renderer and require their
own coverage. No production change. All 1,833 session tests / 405 files, session
build, root checks and git diff --check pass. Logs: .tmp/pivot957-focused.log,
.tmp/pivot957-session.log, .tmp/pivot957-build.log and .tmp/pivot957-check.log.
Remaining legacy cases, source-first priority and broader acceptance stay open.
Performance optimization remains deferred.

### Increment 958 — Small destination insertion

Migrated the original 3x3 Region/Units/Sales fixture through the current public
Pivot insertion API. The report occupies A1:C4, the source remains exactly 3x3,
and the destination expands to exactly 4x3. Generated totals are 5 units and 50
sales. One undo/redo step restores the exact canonical document, active sheet and
selection, including removal/recreation of the destination.

Full original source, digest, removed declaration and mapping are archived in
workbook-pivot-small-sheet-retirement.json. No production change. The legacy
multi-window case remains live: current frame construction paints each pane
independently, so global deduplication cannot be claimed from per-window tests.
All 1,833 session tests / 406 files, session build, root checks and diff whitespace
checks pass. Evidence: .tmp/pivot958-focused.log, .tmp/pivot958-session.log,
.tmp/pivot958-build.log and .tmp/pivot958-check.log. Remaining legacy cases,
source-first priority and broader acceptance remain open. Performance stays
deferred.

### Increment 959 — Generated-cell ownership

Migrated the original 20x10 sales fixture and row-field header ownership case.
Current published data are immutable rather than mutable defensive clones. Runtime
write attempts against report anchor, generated layout offset, field identity and
field-ID array, cell style, session bounds and displayed value all fail. Repeated
reads, canonical document and history remain unchanged. Moving the report also
proves captured reads stay stable; exact document undo/redo restores each state.

Full original source/digest, removed declaration and the immutable-data disposition
are in workbook-pivot-cell-ownership-retirement.json. No production change. All
1,833 session tests / 407 files, session build, root checks and diff whitespace
checks pass. Evidence: .tmp/pivot959-focused.log, .tmp/pivot959-session.log,
.tmp/pivot959-build.log and .tmp/pivot959-check.log. The first focused test draft
looked for a layout header in aggregation result cells; the corrected test uses
the public document's retained layout. Remaining legacy cases, source-first
refresh priority and broader acceptance stay open. Performance remains deferred.

### Increment 960 — Preserve definition edits after automatic value refresh

Reproduced source-first failure without the fresh-command retry used by increment
937. The pending field command rejected after the automatic source update won.
The runtime now prepares definition commands again against an advanced automatic
capture when source configuration, source schema and authored definition remain
unchanged. It never publishes the previous candidate. Manual refresh and schema,
source, definition or locale conflicts retain their stale-command protection.

The original source-first session fixture now commits both operations without a
retry, with exact document undo/redo. Runtime cases check new source values and
computed totals, schema-name/type rejection without publication, save/load and
exact history. Existing manual/conflicting-definition tests continue to pass.
The four affected parity mappings were reviewed: assertion bodies and history
helper are unchanged; the optional setup refresh policy defaults to manual.

All 3,893 runtime tests / 806 files, 1,833 session tests / 407 files, 32 Pivot UI
tests, runtime/session builds, root checks and diff whitespace checks pass.
Evidence and source fingerprints: workbook-pivot-source-first-repair.json.
The legacy immediate-cancellation case remains live. Immediate priority and queued
successors across external source publication are not proven by this repair.
Broader acceptance and cleanup remain open; performance optimization is deferred.

### Increment 961 — Queue overlap boundary and compiled-browser checkpoint

Added a gated source-first overlap test with two rapid report edits. The source
write and already-running compatible field edit both commit. The queued successor
returns staleRevision without changing the document/history, preserving the
queue's existing own-commit-only rebase contract across external publication. A
fresh retry succeeds; undo/redo restores each of all three intermediate documents.
Transparent replay across external publications is not implemented or claimed.

All 1,834 session tests / 407 files, app/session builds and root checks pass.
The full compiled Bun.WebView release suite passes 194 tests / 12 groups / 3,055
assertions without retries, using ephemeral browser storage. All 3,626 source,
configuration and test files have an unchanged digest across the build and run.
Evidence: workbook-browser-acceptance-961.json, .tmp/pivot961-focused.log and the
logs referenced by that checkpoint. No production change or performance work.
Three test suites still instantiate the legacy session; eight PivotTable cases
remain live. Immediate-cancellation priority and final cleanup/acceptance stay open.

### Increment 962 — Invalid Pivot insertion

Migrated the original 20x10 sales fixture's invalid placement, disjoint selection
and empty-workbook checks to the current insertion API. Every rejected request
preserves workbook identity, canonical document, selection and history; no source,
report or destination remains. A later valid insertion receives pivot-1,
pivot-source-1 and sheet-2, proving rejected requests consumed no identities,
and exact undo/redo restores the creation in one step.

The disabled read model exposes invalidSelection/emptySource; submit intentionally
returns generic invalidPivotInsertion. That API disposition and the full original
source/digest are in workbook-pivot-invalid-insertion-retirement.json. No production
change. All 1,834 session tests / 408 files, session build, root checks and diff
whitespace checks pass. Logs: .tmp/pivot962-focused.log, .tmp/pivot962-session.log,
.tmp/pivot962-build.log and .tmp/pivot962-check.log. Seven original PivotTable cases
remain live, along with slicer/timeline suites and broader final acceptance.
Performance optimization remains deferred.

### Increment 963 — Semantic Pivot selection

Migrated the original 20x10 sales selection and 30x10 hierarchical layout-change
fixtures. Exact tabular labels, values and report ranges are preserved, as are the
compact hierarchy's disjoint value ranges and full report range. Selection keeps
workbook identity and history unchanged; navigation removes selection controls.
Layout undo/redo restores exact documents.

Current descriptors intentionally carry expectedRevision, unlike the legacy
stored commands. After changing layout, stale descriptors reject without changing
session state; freshly read descriptors select the original expected compact
ranges. The active cell is A1 during stale assertions, so rejection cannot merely
be attributed to leaving the report. This preserves the established current API
contract from workbook-pivot-selection.test.ts rather than weakening its stale
or navigation guards. Full original source/digest, two removed declarations and
this disposition are in workbook-pivot-selection-retirement.json.

No production change. All 1,834 session tests / 409 files, session build, root
checks and diff whitespace checks pass. Logs: .tmp/pivot963-focused.log (initial
focused run; final strengthened assertions also pass in the full suite),
.tmp/pivot963-session.log, .tmp/pivot963-build.log and .tmp/pivot963-check.log.
Five original PivotTable cases, slicer/timeline cleanup and broader final
acceptance remain open. Performance optimization stays deferred.

### Increment 964 — Empty report insertion

Migrated the original 20x10 Region/Units/Sales range fixture and complete empty
report read-model contract. Preview source range, destination availability and
field kinds are preserved. New-sheet activation selects the blank A1 report;
all field areas remain empty, edit commands remain available, grand-total options
are exposed, and generated layout/value/style have the expected blank semantics.
There are no header/filter controls. Leaving the report removes contextual read
models; exact undo/redo restores the whole insertion in one history step.

Full original source/digest, removed test and its unused cellValue helper are in
workbook-pivot-empty-insertion-retirement.json. The mapping documents current IDs,
source-label syntax, explicit empty placement and split semantic read APIs.
No production change. All 1,834 session tests / 410 files, session build, root
checks and diff whitespace checks pass. Logs: .tmp/pivot964-focused.log,
.tmp/pivot964-session.log, .tmp/pivot964-build.log and .tmp/pivot964-check.log.
Four original PivotTable cases remain, plus slicer/timeline cleanup and final
acceptance. Performance optimization remains deferred.

### Increment 965 — Field rejection and report-filter members

Migrated two original cases together. Unknown command, missing report/item and
malformed field/area edits reject without changing workbook identity, canonical
document, selection or history. Added a real stale-command replay check after a
valid edit, followed by exact undo/redo.

The original extra-East sales fixture retains East count 2 / West count 1, selected
East total 60, included-record counts, active headers, clear, invalid member
rejection and exact document history. Immutable filter targets replace mutable
clones. Header reads do not prepare sources. Existing DOM coverage verifies
host-owned open/close/cancel and restoration; a new DOM case proves staged empty
selection applies once and undo/redo restores exact documents. Selecting none is
an existing intentional current behavior, replacing the legacy rejection of empty
selection; it is not claimed as identical behavior.

Full original source/digest, removed declarations/import and API dispositions are
in workbook-pivot-invalid-and-filter-retirement.json. No production change. All
1,834 session tests / 412 files, five report-filter DOM tests, session/app builds,
root checks and diff whitespace checks pass. Logs: .tmp/pivot965-focused.log,
.tmp/pivot965-members.log, .tmp/pivot965-session.log, .tmp/pivot965-app-final.log,
.tmp/pivot965-build.log, .tmp/pivot965-app-build.log and .tmp/pivot965-check.log.
Two original PivotTable cases remain: immediate refresh priority and overlapping
grid windows. Slicer/timeline retirement and broader final acceptance stay open.
Performance optimization remains deferred.

### Increment 966 — Window reads and pane clipping

Mapped the original overlapping B2:C2 / C2 reads to the current single-window
semantic and canvas APIs using the original 20x10 sales fixture. Exact coordinates,
values 2/20, absent field controls, A1:C4 report bounds and no source preparation
are verified. A real frozen-pane frame also verifies B2 in frozen columns and C2
in the body, with complete report outline bounds and unchanged workbook/history.

The old global union/deduplication API has no current counterpart. Pane inputs
intentionally include overscan: the initial test exposed an extra B2 body entry.
Final assertions prove that entry ends exactly at the body clip start, while the
frozen pane contains B2 once and ends before C2. Pane clips meet without overlap.
Existing grid-viewport-canvas tests verify that painting applies those pane clips.
No test-side deduplicated union or claim of global list deduplication is used.
This API disposition, original source/digest and probe log are archived in
workbook-pivot-window-retirement.json.

No production change. All 397 renderer tests / 89 files, 1,833 session tests / 412
files, renderer/session builds, root checks and diff whitespace checks pass.
Logs: .tmp/pivot966-focused-final.log, .tmp/pivot966-renderer.log,
.tmp/pivot966-session.log, .tmp/pivot966-renderer-build.log,
.tmp/pivot966-session-build.log and .tmp/pivot966-check.log. Only the original
immediate-refresh-priority case remains in the legacy PivotTable suite. Broader
retirement and acceptance remain open; performance optimization stays deferred.

### Increment 967 — Final PivotTable suite retirement

Strengthened both field-first and source-first overlap cases to observe every
published workbook: exactly two versions, each with coherent source input,
retained capture, authored definition and projected values. Both commands commit
without retry; late old output causes no publication. Added cancellation while
both commands are suspended: both computations cancel, both outcomes reject, and
neither document nor history changes even when both host results arrive late.

Retired the last legacy PivotTable case and deleted its exhausted suite/private
harness. The full source and scheduling disposition are archived in
workbook-pivot-priority-retirement.json. Legacy synchronous worker preemption is
replaced by the current atomic source-write publication contract, consistent with
the rewrite's explicit atomic-edit scheduling differences. Optional earlier
preemption is deferred performance work, not an unverified data-integrity claim.
No production change this increment; the source-first repair remains increment 960.

All five focused concurrency cases and all 1,833 session tests / 411 files,
session build, root checks and diff whitespace checks pass. Logs:
.tmp/pivot967-focused.log, .tmp/pivot967-session.log, .tmp/pivot967-build.log and
.tmp/pivot967-check.log. Two suites still construct the legacy session: slicers
and timelines, with 11 remaining cases. Their production dependencies and final
architecture/adapter acceptance remain open. Performance optimization is deferred.

### Increment 968 — Timeline suite retirement

Migrated the complete legacy timeline suite using its original 30x14 fixture,
four numeric dates across 2024/2025, Product grouping, formatted date source and
A9 report. Only Date offers timeline insertion. Four initially selected monthly
buckets retain count 1; April selection totals 30, extending to January 2025 totals
70, and switching to year preserves the filter. Exact document undo/redo now
covers insertion and each of the three edits, and captured reads remain stable.

The old suite/private fixture is removed and archived with source digest and API
mapping in workbook-timeline-session-retirement.json. The current insertion
model omits source kind, so the test checks it through retained schema instead;
object geometry is explicitly supplied from the suggested cell. No production
change. All 1,833 session tests / 411 files, session build, root checks and diff
whitespace checks pass. Logs: .tmp/pivot968-focused-final.log,
.tmp/pivot968-session.log, .tmp/pivot968-build.log and .tmp/pivot968-check.log.
Only the ten-case legacy slicer suite still constructs SpreadsheetSession. Its
shared-report concurrency, errors, cancellation and connection contracts must be
mapped before deleting the remaining legacy facets. Broader final acceptance
remains open. Performance optimization stays deferred.

### Increment 969 — Slicer insertion, formatting and connections

Migrated three original cases using the 30x12 Region/Product/Sales fixture and
A9 report. Preserved C9 insertion suggestion, source field kinds, Region member
keys/counts, selection/contextual editor, toggle-East-to-West filtering and exact
insertion/filter history. Refreshed source currency format retains $1,234.50.
The connection fixture retains compatible A17 and separate-source A23 reports:
connect sibling, filter both, disconnect original and restore every intermediate
document. Forged incompatible connections reject without changing history/state.

Current connection UI omits incompatible reports rather than showing disabled
entries. Current toggle descriptors carry intent rather than a precomputed list,
and selected-object editor state is distinct from explicit object reads. These
API differences, original source/digest and removed declarations are archived in
workbook-slicer-basics-retirement.json. No production change. All three focused
cases and all 1,833 session tests / 412 files, session build, root checks and diff
whitespace checks pass. Logs: .tmp/pivot969-focused.log, .tmp/pivot969-session.log,
.tmp/pivot969-build.log and .tmp/pivot969-check.log. Seven async legacy slicer cases
remain; remaining production retirement and final acceptance are still open.
Performance optimization stays deferred.

### Increment 970 — Slicer command feedback and failure retirement

Current slicer selection commands returned failures globally but exposed no
initiating-object pending/error read model. Added transient session-owned feedback
for slicer selection and timeline range commands. The renderer passes the read
model through; React displays filtering status, aria-busy and the originating
error. Captured reads remain immutable. Retry clears the previous error; older
completions cannot replace newer feedback, and deletion/restoration, cancellation
and disposal cannot attach late feedback to an object.

Replaced two legacy async cases using the original 30x12 fixture and A9 report.
Worker failure preserves workbook/history, retry commits East filtering with exact
undo/redo, and a locale change rejects the stale result without altering the newer
workbook/history or attributing failure to a sibling slicer. Six current session
cases include lifecycle and out-of-order feedback guards. DOM coverage proves
error placement, remount persistence and retry. Original source, digest, removed
cases and outcome-code mapping are archived in workbook-slicer-feedback-retirement.json.
The new pending count describes commands initiated by that object; it does not
claim shared-report locking. Five legacy slicer cases remain for shared-owner
coordination, refresh attribution and undo cancellation. Broader retirement and
final acceptance remain open. Performance optimization stays deferred.

Validation: all 1,837 session tests / 413 files, 994 app tests / 151 files and
397 renderer tests / 89 files pass. Session/renderer type builds, app production
build, root checks and diff whitespace checks pass. Logs: .tmp/pivot970-session.log,
.tmp/pivot970-app.log, .tmp/pivot970-renderer.log, .tmp/pivot970-session-build.log,
.tmp/pivot970-renderer-build.log, .tmp/pivot970-build.log and .tmp/pivot970-check.log.
The compiled browser checkpoint remains increment 961 and predates this repair;
DOM validation here is not a claim of a new compiled-browser acceptance run.

### Increment 971 — Shared-source slicer command ordering

The three original coordination fixtures exposed concurrent starts for selections
sharing a report, a selection behind explicit refresh, and a sibling selection
behind shared-source refresh. Added a session-owned source queue for slicer and
timeline selections plus explicit Refresh/Refresh All commands. Shared sources
reserve submission order; independent sources may start concurrently. Captured
revision descriptors advance only across this queue's contiguous completed
commits. An unrelated publication still rejects a queued descriptor as stale.
Undo/redo, cancellation, history clearing and disposal cancel queued work.

Slicer isBusy now describes shared-source session work while pendingCommandCount
and lastError remain attributed to the initiating object. React renders the busy
read model for affected siblings without copying errors to them. The previous
feedback-order test now uses a stale descriptor rejected at admission while the
older valid selection is suspended, preserving the older-completion guard under
the new serialization contract.

Seven coordination tests cover original selection/refresh/shared-refresh cases,
external-edit rejection, cancellation, independent sources and Refresh All.
They verify both filters and numeric results, unchanged pending publications,
shared-source result revisions and exact two-command undo/redo. The existing
calculation cache reuses identical sibling calculations; both reports refresh
atomically with one worker request. This differs from the old two-request fixture
without changing the required publication. Original source, digest, removed cases
and this disposition are archived in workbook-slicer-coordination-retirement.json.
Two legacy slicer cases remain: undo removing an initiating object and unrelated
refresh attribution. Broader retirement/final acceptance remain open. Performance
optimization stays deferred; no targets or computation budgets were relaxed.

Broad validation found unnecessary queue notifications when no slicer used the
pending sources. Session busy snapshots now include only sources used by slicers;
all four original synchronous refresh notification/identity assertions pass
unchanged. If object enumeration hits its read limit, busy metadata conservatively
retains the pending source IDs without changing command budgets or admission.
The first app run also exposed two existing asynchronous test races: a shortcut
reopened the hyperlink dialog before Save had closed it, and Replace asserted its
completion message immediately after the click. Those assertions now wait for the
actual dialog close/message, without fixed delays or weaker content assertions.

Final validation: 1,841 session tests / 414 files and 994 app tests / 151 files
pass. The final hyperlink test additionally waits for Save to close before its
cell assertion; all 11 file/UI tests pass after that ordering refinement.
Session type build, app production build, root checks and diff whitespace checks
pass. Logs: .tmp/pivot971-session-final.log, .tmp/pivot971-app-final.log,
.tmp/pivot971-files-final2.log, .tmp/pivot971-regression.log,
.tmp/pivot971-session-build-final.log, .tmp/pivot971-build-final.log and
.tmp/pivot971-check-final.log. Earlier failing logs are retained as evidence of
the discovered issues. This is not a new compiled-browser acceptance checkpoint.

### Increment 972 — Final legacy slicer suite and unused test helpers

Replaced the final two legacy slicer cases with the original 30x12 source, A9
Product/Sales report and Region slicer. Undo during East filtering restores the
exact pre-insertion document and removes the initiating object; a queued West
successor also cancels without starting another worker. Late output cannot
publish, and redo restores the exact unfiltered insertion. Raw workbook refresh
failure preserves workbook/history and never acquires slicer busy/error feedback.
Current undo uses explicit rejected/canceled outcomes rather than the old nested
staleComputation outcome. No production change.

The exhausted pivot-slicer-session.test.ts and its private engine/session fixture
are removed and archived in workbook-slicer-final-retirement.json. No repository
code now constructs SpreadsheetSession. Removed unused engine/session projection,
annotation and history helpers from range-mutation-metamorphic.ts; retained seed,
thread-fixture, generator and label declarations are byte-identical. Their seven
current consumers pass all 46 tests. Original helper source/digest and removal
rationale are archived in workbook-range-helper-cleanup.json.

Recorded literal import/export dependencies for eight remaining legacy session
roots in workbook-legacy-session-dependencies-972.json. SpreadsheetSession itself
has only its public barrel export left; facets still expose types used by other
helpers and three named public consumers. This inventory is a starting point for
production removal, not proof that all transitive helpers or barrel exports are
unused. Production retirement and broader final acceptance remain open.
Performance optimization stays deferred.

Validation: all 1,842 session tests / 414 files pass, as do the 46 focused helper
consumer tests, session type build, root checks and diff whitespace checks.
Logs: .tmp/pivot972-focused.log, .tmp/pivot972-session.log,
.tmp/pivot972-helper.log, .tmp/pivot972-build-final.log and
.tmp/pivot972-check-final.log. The app/browser acceptance scope is unchanged;
this increment changes tests, removes unused test-helper code and records the
remaining production dependency inventory.

### Increment 973 — Remove the legacy session composition and unused facets

Removed SpreadsheetSession, its selection/sheet facets and legacy history after
inventory 972 and a repeated symbol/import search showed no live construction or
consumer beyond their own composition and barrel exports. Removed those unused
public exports. The full original working-tree sources and digests are archived
in workbook-legacy-session-root-removal.json. Existing negative import mocks still
work with the absent module; focused current tests verify that removal.

Removed SheetObjectSessionFacet and its private mutation, timeline and command
implementation. Fourteen command/read-model type declarations are preserved
byte-for-byte in legacy-sheet-object-read-models.ts for remaining renderer/UI
consumers; imports are type-only and the public barrel points to this compatibility
module. Unused context/state/session API types are removed. Source, digest and
retained declarations are archived in workbook-sheet-object-facet-removal.json.
Five old files containing 2,203 lines are replaced by 211 lines of compatibility
types, a net removal of 1,992 lines before barrel changes.

The PivotTable facet and its source-lifecycle/drill-through helpers still depend
on legacy context types; these require their own dependency review. Legacy chart
conversion also has focused tests and remains pending. No current spreadsheet
behavior was changed or performance optimization attempted. Broader production
retirement and final acceptance remain open.

Validation: all 1,842 session tests / 414 files, 397 renderer tests / 89 files and
994 app tests / 151 files pass. Session and renderer type builds, app production
build, root checks and diff whitespace checks pass. Archive checks prove each
removed source digest and byte-identical retained type declarations. Logs:
.tmp/pivot973-session.log, .tmp/pivot973-renderer.log, .tmp/pivot973-app.log,
.tmp/pivot973-session-build.log, .tmp/pivot973-renderer-build.log,
.tmp/pivot973-build-final.log and .tmp/pivot973-check.log. Compiled-browser
acceptance remains a separate outstanding checkpoint after product cleanup.

### Increment 974 — Remove the legacy PivotTable facet and its executable helpers

Removed the unused PivotTableSessionFacet together with the old command
validation, source lifecycle, drill-through dispatch, command queue and session
kernel. Repository import/symbol review showed that this executable group had no
remaining consumers after composition removal 973. Their full working-tree
sources and digests are archived in workbook-pivot-facet-removal.json.

Preserved 52 exported command/read-model declaration bodies byte-for-byte in
legacy-pivot-table-read-models.ts, with type-only imports and the selection-target
type re-export. Rewired the public barrel and three remaining read-model helpers'
type imports; removed the unused facet API/context/state types. Six files totaling
5,414 lines are replaced by 804 compatibility-type lines (4,610 lines removed
before importer changes). No current WorkbookSession commands were changed.

Remaining legacy read-model helpers and chart conversion still need their own
consumer/test review. This removal does not claim completion of all architecture,
adapter or final acceptance gates. Performance optimization stays deferred.

Package validation passes all 1,842 session tests / 414 files, 397 renderer tests /
89 files, session/renderer type builds, app build and root checks. The initial full
app pass had one five-second PivotTable test timeout while type builds were also
running. A complete rerun without concurrent builds passes all 994 app tests /
151 files; no test timeout or assertion was changed. The first failure remains in
.tmp/pivot974-app.log, and the successful full rerun is .tmp/pivot974-app-final.log.
This timing observation is not proof of a root cause or a performance guarantee.
Other logs: .tmp/pivot974-session.log, .tmp/pivot974-renderer.log,
.tmp/pivot974-session-build.log, .tmp/pivot974-renderer-build.log,
.tmp/pivot974-build.log and .tmp/pivot974-check.log.

Fresh compiled-browser acceptance passes 194 tests / 3,055 assertions across all
12 release groups, with zero failures and zero retries. Source fingerprint before
build and after browser completion matches across 3,627 source/config files:
5ec9b4f4d84315167be7564ad2e4da309516540d8cd3238b63c28b2fba66ca89.
The complete checkpoint and prior app-timeout disclosure are recorded in
workbook-browser-acceptance-974.json. Logs: .tmp/release974-build.log and
.tmp/release974-browser.log. This updates browser acceptance through the slicer
repairs and removals without claiming exhaustive adapter/full-workspace/final
architecture completion. No performance benchmarks were run.

### Increment 975 — Remove orphaned PivotTable derivation helpers

Removed the five legacy manual-grouping, axis/filter/grid read-model and selection
modules after repository imports showed no executable consumer outside the closed
helper group. Their public barrel consumers were type-only. Moved the 14 required
exported type declarations unchanged into legacy-pivot-table-read-models.ts and
rewired the public type exports. Both those declarations and the prior 52 were
verified byte-for-byte against their archived sources, leaving one explicit
compatibility module with no executable derivation.

The five old modules contained 1,531 lines; consolidating the required types adds
131 lines to the compatibility module, a net removal of 1,400 lines. Full original
sources, digests, previous compatibility/barrel sources and the consumer-review
basis are archived in workbook-pivot-helper-removal.json. No current session or
renderer behavior changed, and no tests or performance limits were removed.
Remaining chart compatibility, broader adapter comparisons and final architecture
acceptance remain open. Performance optimization stays deferred.

Validation: all 1,842 session tests / 414 files and 397 renderer tests / 89 files
pass, as do 38 focused PivotTable/slicer/timeline/chart UI tests across four files.
Session/renderer type builds, app production build, root checks and diff whitespace
checks pass. Logs: .tmp/pivot975-session.log, .tmp/pivot975-renderer.log,
.tmp/pivot975-dom.log, .tmp/pivot975-session-build.log,
.tmp/pivot975-renderer-build.log, .tmp/pivot975-build.log and
.tmp/pivot975-check.log. Full-app and compiled-browser checkpoints remain 974;
this increment adds focused UI validation for the type-only compatibility move.

### Increment 976 — Retire the unused chart point converter

Removed legacy-chart-point-data.ts after repository search found no production
caller. Moved all six rendering obligations into the charts package's
point-render-compatibility.test.ts with independent, explicit point-data fixtures.
The four original categorical/scatter/bubble/semantic-presentation expectations
still compare every rendered primitive, axis, label and style against the old
render contract; null rendering and short categories retain dedicated tests.
Both input contracts are checked for render-time non-mutation.

Converter-specific copy isolation is obsolete with the converter removed. The
current runtime's retained-version/frozen-point isolation, independent scatter
alignment, semantic identity and short-category behavior remain covered by
candidate-chart-data.test.ts. Full original sources, digests and this disposition
are archived in workbook-chart-point-helper-removal.json. This changes no runtime
chart production or performance budgets; optimization remains deferred in
workbook-deferred-performance.md.

Validation: 59 chart tests / 5 files and 18 focused runtime chart tests / 4 files
pass, along with charts/session type builds and root checks. The first charts type
build identified missing explicit chartType in a new fixture; corrected before
final validation. Logs: .tmp/chart976-charts.log, .tmp/chart976-runtime.log,
.tmp/chart976-charts-build.log, .tmp/chart976-session-build.log and
.tmp/chart976-check.log. Broader adapter comparisons, final architecture review
and a refreshed full-workspace acceptance run remain open.

### Increment 986 — Fresh full acceptance and remaining type inventory

Full sequential npm test passes all 37 builds, root checks and 11,727 tests across
1,779 files / 37 workspaces. The compiled release run passes 194 tests and 3,055
assertions across 12 browser groups with no failures or retries. The source digest
is unchanged across build, workspace tests and browser execution. See
workbook-acceptance-986.json for commands, per-workspace counts and log hashes.

A read-only inventory of three remaining compatibility modules found 81 exported
declarations, seven external consumer roots and a 24-declaration transitive
closure. The 57 unreachable declarations are candidates for removal after export
and consumer review; no source was removed during this checkpoint. Consumer paths,
module hashes and limitations are in workbook-compatibility-inventory-986.json.
Overall legacy/adapter/architecture acceptance remains open. Performance work and
budget remediation remain deferred.

### Increment 987 — Retire unused compatibility declarations

Revalidated the three compatibility module hashes from inventory 986 and removed
its 57 unreachable type/interface declarations and their session-barrel exports.
Deleted the now-empty legacy-data-validation-read-models.ts. Reduced the Pivot
compatibility module from 935 to 327 lines and the sheet-object module from 211
to 159 lines; together with the deleted 13-line module and 59 removed barrel lines,
the change removes 732 lines. All 24 retained declaration bodies are byte-identical.

Full original sources/digests, removed and retained names and retained declaration
bodies are archived in workbook-compatibility-type-removal-987.json. A fresh
repository TS/TSX search finds no references to the 57 retired declarations.
Remaining public types still support the inventoried renderer/UI consumers; that
does not establish that those consumers are required final architecture.

Session and renderer type builds, app production build, root checks and diff
whitespace checks pass. A TypeScript erasure comparison also verifies identical
emitted JavaScript for both edited compatibility modules and the session barrel;
the removed module emitted only an empty module marker. No executable behavior or
tests changed. Logs: .tmp/cleanup987-session-build.log,
.tmp/cleanup987-renderer-build.log, .tmp/cleanup987-app-build.log,
.tmp/cleanup987-check.log and .tmp/cleanup987-erasure.json. Full runtime/browser
acceptance remains checkpoint 986, rather than being claimed rerun here.
Performance work remains deferred.

### Increment 988 — Retire unused legacy object-placement command wrapper

Removed withGridSuggestedSheetObjectPlacement, its legacy command-kind/default-size
handling and now-unused clamping helper after references showed no production
caller, only barrel re-exports and its tests. Removed the renderer/app re-exports
and an unused app re-export of SpreadsheetSheetObjectCommand. Current chart and
slicer insertion already use createGridSuggestedObjectAnchor.

Migrated all four placement tests to the current anchor API, retaining the original
layout/collision fixtures and sheet-edge/wrap-around assertions. Default dimensions
now belong to current insertion: added a direct assertion for the existing 230x260
slicer size and 16/12 offsets. The legacy 220x280 default and zero vertical inset
are explicitly obsolete; supplied 220x280 dimensions still exercise the original
collision fixtures. No product placement behavior changed. AST comparison confirms
all nine retained placement functions are byte-identical to their archived source.

Full original sources and dispositions are in
workbook-placement-wrapper-removal-988.json. Net removal is 103 lines across source,
exports and migrated tests. All 397 renderer tests / 89 files, renderer type build,
production app build, root checks and diff whitespace checks pass. Logs:
.tmp/cleanup988-focused.log, .tmp/cleanup988-renderer.log,
.tmp/cleanup988-renderer-build.log, .tmp/cleanup988-app-build.log,
.tmp/cleanup988-check.log and .tmp/cleanup988-retained-functions.json.
Remaining old Pivot/sheet-object overlay consumers still require review; they were
not removed by this change. Full workspace/browser acceptance remains 986.

### Increment 989 — Retire the unused legacy Pivot overlay path

Removed pivot-table-overlay-view-model.ts (444 lines), its three-case legacy test
suite, and the now-unreferenced 327-line legacy-pivot-table-read-models.ts. Removed
all associated renderer/session/app barrel exports. A fresh TS/TSX search finds no
remaining references to the retired nine renderer declarations or 16 session types.
Full original sources, digests and assertion dispositions are archived in
workbook-pivot-overlay-removal-989.json. Including replacement tests, net removal
is 1,100 lines.

The replacement geometry tests preserve the original dimensions, viewport, scroll,
report bounds, row/column member positions, four-pane visible-edge matrix and empty
state at the current session read-model boundary. The test explicitly mocks that
boundary to isolate renderer geometry; actual session/command behavior remains
covered by the current field/member/window integration suites, which also pass.
Current field controls are 24 pixels (the removed UI used 18), and current report
filters suppress clipped controls; a wider viewport asserts the retained filter
identity and exact placement. Current outlines retain complete report rectangles
and rely on pane clipping, so visible sides are compared by pane position rather
than obsolete array order. The first replacement run exposed that order difference;
only comparison ordering changed, retaining every edge expectation.

The retired generic overlay-cell array/container IDs are obsolete presentation
APIs, not a missing new DOM layer. Current session generated-cell roles/styles and
canvas/window reads remain separate; the focused cell-ownership/grid suites pass.
No current production overlay implementation changed.

Validation: all 397 renderer tests / 89 files, 3 focused session role/ownership tests
/ 2 files, renderer/session type builds, production app build, root checks and diff
whitespace checks pass. Logs: .tmp/cleanup989-focused.log,
.tmp/cleanup989-renderer.log, .tmp/cleanup989-session-focused.log,
.tmp/cleanup989-renderer-build.log, .tmp/cleanup989-session-build.log,
.tmp/cleanup989-app-build.log and .tmp/cleanup989-check.log. Full workspace/browser
acceptance remains 986. Sheet-object compatibility and broader adapter/architecture
review remain open; performance work remains deferred.

### 990 — retire unused slicer metadata compatibility

Removed the obsolete sheet-object overlay's slicer metadata plumbing and the last
legacy-sheet-object-read-models module (eight compatibility declarations). No
production caller supplied that metadata. The live anchor conversion helper and
its private boundary helper are byte-identical to the archived originals; chart
presentation types and the remaining generic overlay builder are retained.

Original sources and SHA-256 digests are preserved in
`workbook-slicer-metadata-removal-990.json`. The original slicer placement test now
uses a real current session with Region/East/West data and a pivot/slicer, passing
its snapshot into createWorkbookSlicerOverlays. Both original rectangles remain
exactly asserted (host 110,65 and sheet 210,65, dimensions 220×280), as does selection.
Current read-model equality and member labels replace the obsolete metadata map
and command discriminants. The generated object ID replaces the fixture-only ID.

All 397 renderer tests / 89 files pass, including the migrated primitive fixture.
Root checks pass and all eight retired names have no remaining TypeScript consumers.
Logs are `.tmp/cleanup990-*.log`. Full workspace/browser acceptance remains 986;
this is a focused cleanup checkpoint, not completion of the broader adapter and
architecture review. Performance optimization remains deferred.

The session and renderer type builds, production app build and diff whitespace
check also pass. The existing app large-chunk warning remains deferred; no budget
or warning threshold was changed.

### 991 — retire the unused generic sheet-object overlay builder

Removed the generic object overlay implementation and its public types after
checking all production consumers: only chart presentation type annotations and
the primitive test still referenced them. The live anchor conversion helper and
its private boundary helper moved unchanged into `sheet-object-anchor.ts`; current
drag/placement imports and the renderer public export point there. Net reduction:
152 lines across this increment, including the replacement test.

The original sources and SHA-256 digests are preserved in
`workbook-sheet-object-overlay-removal-991.json`. The chart primitive test now
creates a current session, writes Month/Revenue and Jan/10, creates the chart and
uses createWorkbookChartOverlays with the original captured layout/transaction.
It retains all bar/value/title/selection/dimension and sheet-rectangle assertions,
adds exact host coordinates 110,65, and checks the anchor on the workbook object.
Generated object IDs and current shared object stacking order replace fixture IDs
and the retired overlay's authored-index passthrough (3 becomes rank 1 for this
single object). Current chart/slicer shared ordering is independently covered by
workbook-slicer-overlay.test.ts. Generic kind/container tags have no live consumer.
Editor, filter and totals assertions in the same transaction remain unchanged.

The app derives chart and pivot-field types from WorkbookChartOverlayViewModel
through its existing renderer facade. Initial direct package imports failed the
boundary check and were replaced; no boundary rule was relaxed. TypeScript
transpilation confirms identical emitted JavaScript for both chart presentation
components. The existing duplicate pivot-field presentation branch remains for
separate review; this increment does not claim its removal.

Validation: 397 renderer tests / 89 files; 24 focused chart-content, workspace-chart
and pivot-conversion DOM tests / 3 files; renderer and production app builds; root
checks; diff whitespace check. All pass. Logs: `.tmp/cleanup991-*.log`. No retired
builder/type/path references remain in TypeScript consumers. Full workspace/browser
acceptance remains 986, and broader adapter/product/architecture completion remains
unproven. The app large-chunk warning and performance budgets remain unchanged.

### 992 — remove duplicate pivot controls from shared chart content

The live WorkbookChartOverlay owns current pivot-field controls and supplied its
chart content with a no-op dispatch callback. The content component's separate
pivotChartReadModel branch had no production provider. Removed that branch,
private button implementation, compatibility prop/type, and no-op callback. Shared
chart geometry, placeholders and the current live toolbar implementation remain.
Net removal is 48 lines including replacement coverage.

Original sources and SHA-256 digests are preserved in
`workbook-chart-content-controls-removal-992.json`. The original French empty-state
and English rerender checks remain in the shared content test. Its second test
now mounts WorkbookChartOverlay with a current renderer frame and the same supplied
Revenue/Jan/Feb/Sales 10/20 presentation fixture plus Month/Summary field command.
It checks title/category rendering, the exact French accessible field label,
exact command dispatch, disabled null-command behavior and no additional dispatch.
It also verifies one toolbar and that field pointer/click events do not trigger
selection or anchor application. The generated object ID replaces the old fixture
ID. Obsolete content-only wrapper IDs/styles are not part of current UI behavior.
The real report-to-field-to-session integration remains covered by the workspace
PivotChart test, included in this run.

All 55 focused chart-content/workspace-chart/workspace-pivot DOM tests / 3 files
pass, as do root checks and diff whitespace checks. Logs: .tmp/cleanup992-*.log.
The requirements document now leads with the actual full checkpoint 986 and marks
892/961 historical, avoiding contradictory current-checkpoint labels. Subsequent
focused checks do not claim a new full workspace/browser acceptance run. Nested
adapter review and final architecture/product acceptance remain open; performance
optimization remains deferred with budgets unchanged.

The first app build identified an un-narrowed chart-frame error/success union in
the replacement test fixture. It now explicitly rejects a read error and requires
one object before composing the supplied presentation model. The final focused
content rerun (2 tests) and production app build pass. Existing large-chunk warnings
are unchanged; no timing or bundle threshold was adjusted.

### 993 — report omitted XLSX workbook preferences

The settings-owner review found silent omission of custom workbook preferences.
Export now warns once when settings differ from current public runtime defaults;
unchanged default settings remain quiet. Nine new cases exercise all seven fields,
a default control and French editor/formula/value/explicit-format behavior through
real bytes and public import/load. Eight cases failed before the fix; all 165 bridge
tests / 29 files pass afterward. The existing temporal fixture's ymd preference now
expects the exact warning without weakening its cell fidelity checks. Details and
remaining workbook-name formula/locale caveats are in the adapter review. Added
default-runtime comparison cost is unmeasured and documented for deferred review.

Validation also passes the workbook-XLSX type build, production app build, root
checks and all 11 workspace file-flow DOM tests. The first type build caught a
private WorkbookSettings type import in the new fixture; it now derives the type
from the public WorkbookDocument settings field. Logs: .tmp/adapter993-tests.log,
.tmp/adapter993-build.log, .tmp/adapter993-app-build.log, .tmp/adapter993-check.log,
.tmp/adapter993-files.log. Full workspace/browser acceptance remains 986.

### 994 — preserve workbook-qualified defined names through XLSX

The adapter review reproduced a 5-to-#NAME? round-trip failure for Budget!Rate
when a local Rate also existed. The bridge now creates collision-free global name
aliases and rewrites tokenized qualified references in the owned export copy.
Cell formulas, defined-name expressions, validation/conditional-format operands,
calculated columns and custom totals use the same mapping. An explicit diagnostic
reports the alias representation. Unknown qualifiers and literal text stay intact.
Three real-byte fixtures verify quoting, local shadowing, collisions, nested
owners, unchanged source documents and live recalculation after import. All 168
bridge tests / 30 files pass; `.tmp/adapter994-before.log` retains the original
failure. See the adapter review for scope and the performance document for the
unmeasured traversal cost. Broader adapter and final acceptance gates remain open.

The workbook-XLSX type build, production app build, root checks and diff whitespace
check also pass (.tmp/adapter994-build.log, .tmp/adapter994-app-build.log and
.tmp/adapter994-check.log). Full workspace/browser acceptance remains 986. The
existing large-chunk warning is unchanged; no thresholds were relaxed.

### 995 — keep auxiliary XLSX names from binding unresolved references

Collision review reproduced previously unresolved formulas becoming valid values
or different errors when export introduced global-name or hyperlink aliases.
A shared reservation pass now excludes auxiliary spellings already present anywhere
in the owned document, including literal reference text, case-insensitively.
Three direct byte tests cover both allocators and source immutability; all 171
bridge tests / 31 files pass. Original failures and final logs use
.tmp/adapter995-*.log. See the adapter review for the explicit dynamic-reference
scope limit and the performance document for unmeasured scanning cost. No timing
budget was changed; broader adapter and final acceptance review remain open.

The workbook-XLSX type build, production app build, root checks and diff whitespace
check also pass (.tmp/adapter995-build.log, .tmp/adapter995-app-build.log and
.tmp/adapter995-check.log). Full workspace/browser acceptance remains 986; this
increment is a focused adapter correctness checkpoint. Existing large-chunk
warnings and benchmark limits remain unchanged.

### 996 — complete workspace/browser validation with recorded recovery

All 37 builds and root checks passed. The initial default-concurrency npm test
completed 12 workspace suites, then reported failures in 16 runtime files during
high machine load. The process remained live and continued creating workers;
after verifying its exact process tree, its Vitest process was deliberately sent
SIGINT to reduce contention. The command exited 130, and is not recorded as a pass.
No product/test source or timeout/budget was changed.

The 16 reported files passed all 54 tests with VITEST_MAX_WORKERS=1. The complete
runtime and remaining suites then passed with VITEST_MAX_WORKERS=2 (app=1).
Across the completed workspace runs: 11,742 tests / 1,782 files / 37 workspaces,
including 3,893 runtime tests, 171 XLSX bridge tests and 994 app tests. All 194
compiled Bun.WebView release tests / 12 groups / 3,055 assertions then passed
without retries. The source digest of 3,630 files is identical before/after the
interrupted run, after workspaces and after browser checks.

`workbook-validation-996.json` records source digests, commands, worker settings,
exit codes, every workspace count and log digests. .tmp/acceptance996-workspaces.log
preserves the interrupted attempt, .tmp/acceptance996-failure-recheck.log the
reported-file recheck, .tmp/acceptance996-remaining.log the complete remaining
suites, and .tmp/acceptance996-browser.log the browser run. The previous clean
default npm test checkpoint remains 986. No performance threshold was relaxed.

A read-only dependency review during validation still finds legacy workbook
imports in session clipboard utilities and session type reexports. Those, nested
adapter/dynamic-reference review and final architecture/product audit remain open.
This checkpoint validates accumulated changes; it does not complete the full goal.

### 997 — retire legacy workbook type reexports from session

Reviewed all 28 names reexported from the old workbook by the session entry point.
Twenty-seven no longer have live consumers through that surface. The only live
contract, SpreadsheetSettings, now derives its six formatting/input fields from
the current public WorkbookDocument settings type, omitting workbookName. It is
exposed by both session entry points through display-format-menu. App displayLanguage
remains separate. The old workbook settings implementation is unchanged.

Removed the unused app getDataValidationMessage helper and its obsolete message-code
reexport. The current source-error helper and its callers remain. The removed helper
had no callers in app/package sources. Net removal is 52 lines. Original sources,
SHA-256 digests and the conservative identifier inventory are preserved in
`workbook-session-type-exports-removal-997.json`. Inventory occurrences of
WorkbookDocument/PersistedState in format/runtime modules refer to their own/direct
contracts, not the retired session exports; builds confirm consumer resolution.

TypeScript transpilation produces identical JavaScript for the session root,
runtime entry, display-format-menu and UI session facade after these type changes
(.tmp/cleanup997-erasure.json). Session/app builds and root checks pass. The only
remaining production source import of @msheet/workbook in session is clipboard.ts;
its implementation and package dependency were deliberately retained for the next
ownership review. Full workspace/browser validation remains checkpoint 996, with
its recorded concurrency recovery; this cleanup is not a new full checkpoint or
completion of the legacy-retirement gate. Performance remains deferred.

All 22 focused settings and validation DOM tests / 4 files also pass. Final logs:
.tmp/cleanup997-session-build.log, .tmp/cleanup997-app-build.log,
.tmp/cleanup997-check.log and .tmp/cleanup997-app-focused.log. Diff whitespace
checks pass. The existing app bundle warning and thresholds are unchanged.

## Cleanup 998 — obsolete clipboard facade and production dependency

A complete consumer trace supersedes the provisional clipboard assessment in
997: no current app/package consumer uses the old clipboard module's payload,
clone or validation exports. Current clipboard behavior uses workbook-clipboard,
clipboard-text and format-owned clipboard codecs. The historical MIME decoder
remains supported in msheet-format. Removed the unused 363-line module and its
unused public exports; paste-special types and values now reexport directly from
paste-special-options. Sources and SHA-256 digests are archived in
workbook-clipboard-module-removal-998.json.

Session production sources now have no imports of @msheet/workbook. Its package
dependency moves to devDependencies because chart-seeded-metamorphic.test.ts
still explicitly uses SpreadsheetEngine; that legacy test requires a separate
obligation review. The public-entry regression mocks the old workbook to throw
and verifies a real current-session write and paste-special normalization.
Existing clipboard ownership, malformed-input and transfer-codec coverage remains.
Performance optimization is deferred, with budgets unchanged.

Validation: all 1,837 session tests / 414 files pass with VITEST_MAX_WORKERS=2,
including the public-entry regression. All nine focused app clipboard tests /
three files pass. Session/app builds, root checks and git diff --check pass. Logs:
.tmp/cleanup998-session-tests.log, .tmp/cleanup998-session-build.log,
.tmp/cleanup998-app-build.log, .tmp/cleanup998-check.log and
.tmp/cleanup998-app-clipboard.log. All validation processes exited successfully.
This focused checkpoint does not replace full checkpoint 996 or close the broader
legacy-retirement and adapter-review work. No timing thresholds were changed.

## Cleanup and correctness 999 — seeded Scatter coverage

Migrated all twelve cases of chart-seeded-metamorphic.test.ts from
SpreadsheetEngine to current WorkbookSession commands, WorkbookChartData and
createChartPointRenderViewModel. The six original seeds, PRNG, generation order,
range coordinates, hidden-role selections, expected values and labels, and
reversibility assertions remain. The original full test and package manifests
are archived with SHA-256 digests in workbook-chart-seeded-retirement-999.json.
Current point records replace legacy parallel arrays in the assertions. Sessions
are disposed in finally blocks and all mutation outcomes are checked.

The migration initially failed nine cases: six lost category labels after
independent role hiding, and three lost trailing gaps when explicit roles were
shorter than the category range. This exposed a real current-runtime gap rather
than a reason to weaken the inherited expectations. read-candidate-chart-data
now retains label positions for Scatter charts with independently authored
values, while retaining paired point visibility and cardinality. Indexed source
series and Bubble behavior are unchanged. Position retention charges the existing
materialization budget. The direct runtime regression also verifies completely
hidden roles, unfiltered projection, and undo/redo.

All twelve seeded cases pass after the fix. The sole actual old-workbook import
in session tests is gone, so its remaining development dependency is removed from
both package manifest and lockfile. Negative mocks remain as dependency guards.
Full suite/build results follow below; this is not full-goal completion.

Validation 999: all 3,894 workbook-runtime tests / 807 files and all 1,837
session tests / 414 files pass with VITEST_MAX_WORKERS=2. Runtime/session/app
builds and root checks pass. The session build initially found an implicit-any
test-helper array; an explicit type corrected it without changing behavior.
Initial failing seeded evidence: .tmp/cleanup999-seeded.log; all twelve pass in
.tmp/cleanup999-seeded-fixed.log and the full session run. Full logs:
.tmp/cleanup999-runtime-tests.log, .tmp/cleanup999-session-tests.log,
.tmp/cleanup999-runtime-build.log, .tmp/cleanup999-session-build.log,
.tmp/cleanup999-app-build.log, .tmp/cleanup999-check.log. All processes are terminal.
Full workspace/browser checkpoint remains 996; broader adapter and legacy
retirement work remains open. Read-only tracing also identifies an unused old
workbook development dependency in interaction for the next cleanup.

## Cleanup 1000 — app and interaction dependency closure

Removed unused @msheet/workbook development dependencies from apps/msheet and
packages/interaction, including matching lockfile entries. Every remaining
package-local occurrence is a negative test mock; there are no actual source or
test imports. Existing public-entry and interaction-flow tests continue guarding
against loading the retired engine. No runtime implementation changed.

The refreshed direct-import inventory is workbook-remaining-consumers-1000.json:
36 files outside the old workbook import it, all tests or fixtures. Two are in
workbook-runtime, fifteen in workbook-xlsx (including external interoperability),
and nineteen in msheet-format. This is a direct-import inventory, not proof of
transitive closure or permission to delete the old package immediately.

The two runtime oracle suites are replace-find-text.test.ts and
calculation-parity.test.ts. Their finite original input/result matrices can be
retained as explicit fixtures to remove dependence on executing the old engine.
The format suites need separate current-feature versus historical-native
disposition: current round-trip and interoperability obligations remain, while
v0/v1 native compatibility was explicitly removed from scope.

Native migration is still reachable from RuntimeMsheetFormatAdapter.import for
versions 0/1. The app also still handles the legacy-native-migrated diagnostic in
mount-workbook-workspace.tsx and WorkbookFileWarnings.tsx. Retiring this excluded
flow must cover that complete source/consumer chain and preserve current v2
validation, ownership and round-trip tests. This identified work remains open.

Validation 1000: all 96 interaction tests / 15 files and 994 app tests / 151 files
pass. Interaction/app builds, root checks and git diff --check pass. Logs are
.tmp/cleanup1000-interaction-tests.log, .tmp/cleanup1000-interaction-build.log,
.tmp/cleanup1000-app-tests.log, .tmp/cleanup1000-app-build.log and
.tmp/cleanup1000-check.log. Both validation processes exited successfully.
The app suite used one worker; timing thresholds and the existing bundle warning
are unchanged. This dependency-only checkpoint does not replace full checkpoint
996 or close the remaining legacy/adapter/final-product review.

## Cleanup 1001 — retire native v0/v1 migration from the current product

Removed the current adapter's v0/v1 migration branch, all eight private migration
implementation files, and twelve migration-only test files (766 lines across the
twenty removed files). Their full sources and SHA-256 digests are preserved in
workbook-native-migration-removal-1001.json. This follows the explicit native
compatibility scope exclusion; historical normalization and recalculation are
intentionally no longer product behavior. The current native adapter reports
unsupported-version before interpreting a v0/v1 document.

Removed the app's legacyMigrated state, workspace prop/banner, diagnostic
exception and English/French strings. New app tests verify both rejected versions
leave the active session snapshot unchanged, never replace the document and
publish no diagnostics. New adapter cases cover empty, shaped and null historical
documents. Current v2 numeric-backend capture/reload coverage remains; only its
v0/v1 migration cases were removed. Historical clipboard codecs are unrelated and
remain unchanged.

The first native run identified one historical error-code assertion; it now
expects unsupported-version rather than invalid-document, with its original
source archived in workbook-native-version-assertion-1001.json. The first root
check identified ten parity evidence references to removed migration tests.
Those original entries are archived in workbook-native-evidence-removal-1001.json.
Their reviewed api-migration dispositions now explicitly describe the user scope
exclusion and version rejection, not behavioral equivalence. Existing current
print-settings and domain Pivot-definition evidence remains in those mappings.
The evidence checker itself and all budget thresholds are unchanged.

Final validation: 58 native tests / 17 files and 17 app file-flow tests / 5 files
pass; native/app builds and root checks pass, including all 871 reviewed evidence
dispositions. Logs: .tmp/cleanup1001-native-tests-final.log,
.tmp/cleanup1001-native-build.log, .tmp/cleanup1001-app-files.log,
.tmp/cleanup1001-app-build.log and .tmp/cleanup1001-check-final.log. Initial failed
checks remain in .tmp/cleanup1001-native-tests.log and .tmp/cleanup1001-check.log.
All processes are terminal and git diff --check passes.

Remaining: the package's old root native serializer/adapter/document contracts
still serve legacy tests; they are separate from the removed current-product
migration chain. Their source/test closure, current-feature fixture disposition,
other old-workbook consumers and final product/adapter acceptance remain open.
Full workspace/browser checkpoint remains 996. Performance optimization remains
deferred; removing the migration chunk is cleanup, not a measured speed claim.

## Cleanup 1002 — current native reference round trips

The old native codec still has four suites exercising current spreadsheet
behavior, so their obligations cannot be removed merely because v0/v1 import
compatibility is excluded. Migrated structural-reference-roundtrip.test.ts and
range-move-reference-roundtrip.test.ts to current WorkbookRuntime commands and
RuntimeMsheetFormatAdapter. Original sources/digests are archived in
workbook-native-reference-retirement-1002.json.

Both original structural seeds and the LCG/draw order, grid dimensions, source
coordinates, bubble X/Y/size/category references, title/axis/name references,
insert axis/index, renamed sheet and reordered sheet remain. Exact complete
document round trips now exercise native v2 bytes, and a loaded runtime must
resolve identical chart data. Both same-sheet/cross-sheet moves retain the
original source/destination blocks, formulas and expected translated text,
hyperlink ownership, defined name, validation range, chart object ownership and
title/category/X/Y/size references. Current range.move owns transfer metadata;
test-side legacy payload/write assembly is removed. Every command result is
checked, source documents remain equal after export, and all runtimes are disposed.

The first run caught the port's assumed dv-1 identifier. The fixture now captures
the one created validation rule's ID before moving, matching the original
fixture's returned-ID behavior; no expected reference or ownership assertion was
weakened. All four migrated scenarios pass within the 58-test native suite.
Production code is unchanged. Delete-shift, cut-insert and old native codec
fixtures still require current-feature disposition before final codec deletion.

Final validation 1002: all 58 native tests / 17 files, native package build, root
checks and git diff --check pass. Logs: .tmp/cleanup1002-native-tests-final.log,
.tmp/cleanup1002-native-build.log and .tmp/cleanup1002-check.log. The initial
fixture-ID failure remains in .tmp/cleanup1002-native-tests.log. Both test/build
processes are terminal. This test migration removes two direct old-engine import
files and a net 68 lines; it does not replace full acceptance checkpoint 996.
Performance work remains deferred with thresholds unchanged.

## Cleanup 1003 — native delete-shift round trips

Migrated all four delete-cells-roundtrip cases to current WorkbookRuntime commands
and native v2 bytes. Original source/digest is archived in
workbook-native-delete-retirement-1003.json. Both up/left fixtures retain their
20x16 grids, Grid/Audit sheets, source/delete coordinates, Region/Amount/East/42
cells, formatting, exact comment identities, note, hyperlinks, end-owned top
border, conditional formatting, validation, named range, print area, fixed Pivot
source/field/measure identities and chart. The pre-export shifted Region/note and
=Grid!D4 assertions remain, with explicit thread equality added. Native output
must match the entire current document on import and public runtime reload.

Both 12x12 table/merge cases still delete the original B2:C3 table, detach its
chart source, and shrink the directional F6:F7 or F6:G6 merge through a one-cell
deletion to no merge. The original empty merge record assertion remains {}.
The first port run mistakenly expected an array; correcting that test-only
assumption restored the original assertion. No production defect or behavior
change was involved. Both suites additionally compare reloaded chart data,
assert empty adapter diagnostics and source immutability, check every mutation
outcome and dispose every runtime even on failure.

All 58 native tests / 17 files pass. This removes one more old-engine/old-codec
consumer and 89 net test lines. Cut-insertion and the remaining general native
codec fixtures still require current-feature disposition before codec deletion.

Final validation 1003: native package build, root checks and git diff --check
also pass. Logs: .tmp/cleanup1003-tests-final.log, .tmp/cleanup1003-build.log and
.tmp/cleanup1003-check.log. Initial fixture failure remains recorded in
.tmp/cleanup1003-tests.log. Both validation processes are terminal. Full
workspace/browser checkpoint remains 996; broader retirement/adapter/product
acceptance remains open. Performance work and threshold changes remain deferred.

## Cleanup 1004 — native cut-insertion round trips

Migrated both down/right insert-cut-cells scenarios to current WorkbookRuntime
range.move with insertCells placement and native v2 bytes. Original complete
source/digest is archived in workbook-native-insert-cut-retirement-1004.json.
The original 24x16 grid, Inputs/Report/Audit owners, A1:B3 source, E5:F7 target,
shifted lanes, formulas, moved hyperlink, both defined names, CF formula and DV
range references, fixed Pivot source/field/measure identities and Bubble chart
source/category/name/X/Y/size inputs remain. All original final reference and
ownership assertions are retained through a read-only projection of the current
cell-record array; it does not transform references or mutate the document.

All four warning coordinates are asserted exactly in both directions. The current
headless outcome exposes behavior=warn, constraint=list and allowedValues
East/West instead of the old English message/code/conditionKind tuple. The test
asserts that complete semantic outcome and the actual target rule ID rather than
assuming the retired engine's dv-2 allocation. Browser message presentation is
not a native-format responsibility. Transfer metadata is now derived by the
current command rather than assembled by the test from old clipboard helpers.

Added complete document undo/redo checks around the move, exact native byte
import equality, reloaded live chart-data equality, empty import/export diagnostics,
source immutability and unconditional runtime disposal. Both scenarios pass
without a production-code change. All 58 native tests / 17 files pass. This removes
one more old-engine/old-codec consumer and 124 net test lines.

The remaining native old-engine import files are native-workbook.test.ts,
msheet-adapter.test.ts, legacy-native-document-contract.test.ts and their
rich-workbook.fixture.ts helper. General current native feature/validation
obligations still need disposition before retiring that codec; historical v0/v1
acceptance remains explicitly excluded.

Final validation 1004: native package build, root checks and git diff --check pass.
Logs: .tmp/cleanup1004-tests.log, .tmp/cleanup1004-build.log and
.tmp/cleanup1004-check.log. The validation process exited successfully. Full
workspace/browser checkpoint remains 996; general codec retirement and broader
adapter/product acceptance remain open. Performance work remains deferred.

## Cleanup 1005 — retire the historical native codec

Removed native-workbook.ts, msheet-adapter.ts and legacy-native-document.ts after
migrating the remaining current-product tests. Package root now exports the current
RuntimeMsheetFormatAdapter, v2 version, export helper and native identity/errors.
The /runtime, /runtime-export and /clipboard entries retain their current roles.
No app/package/script consumer remains for the retired parse/serialize/read/write
APIs. Removed the old-workbook dependency and unused formula dependency; Pivot is
test-only and moved to devDependencies. README now describes the actual contract.

Original codec, root exports, tests, rich fixture and manifest are archived with
full sources/digests in workbook-native-codec-removal-1005.json. Current coverage
disposition:
- Everyday Region/Amount, North/1250, South/=B2*2 example, DV list and landscape A4
  print area remain exercised on authored v2 bytes. Reading the historical v1
  golden envelope is excluded, not claimed as preserved.
- Embedded image name/data/description/placement, Bubble source and all explicit
  role ranges, icon-set formula/percent thresholds and flags round-trip exactly.
- Rich workbook preserves French numeric preferences, source cells/formula,
  SalesData, Orders/filter, conditional format, full print settings, chart,
  fixed native-pivot-source/grouping/measure identities and custom color.
  Current ID allocation replaces direct old persisted object injection.
- Complete imported document, canonical reexport bytes and loaded live chart data
  match. Caller mutations to detached JSON cannot mutate the source runtime.
- Typed encoding/envelope/version/document errors remain; ten original malformed
  metadata variants reject on both v2 import and export without input mutation:
  mismatched sheet IDs, bad/all-hidden visibility, gridlines, tab color, crossing
  outlines, invalid collapse flag, permissions, cell protection and orphan reply.
- Current tab-color normalization and gridline/visibility round trips remain.
  Historical omitted-field defaults, v0 migration and equality with the old
  WorkbookDocument type are excluded. The compatibility-only type test is retired.

Initial fixture command rejections were corrected: the runtime assigns CF
priority through the command API, and a table-filter target requires sheetId.
No production algorithm changed and no expected durable feature was removed.

Consumer tracing found an old v1 golden import in the Bun.WebView native-download
test. It now authors a current v2 workbook with the same everyday data and width
160, plus an explicit second sheet. Existing save-copy, forced-save-failure/retry,
reload, invalid-file isolation, XLSX download/warnings and XLSX reopen assertions
remain. The excluded migration-banner assertion becomes current content/sheet
count/save-state checks. Removed the now-unreferenced v1 golden asset and raw
module declaration; original browser/asset sources are archived in
workbook-native-browser-fixture-removal-1005.json.

Validation: all 61 native tests / 16 files, native/app builds, 16 focused app
file-flow tests / 4 files, root checks and git diff --check pass. The unchanged
30-second Bun.WebView native file-flow test passes (one test, no retries).
Logs: .tmp/cleanup1005-native-tests.log, .tmp/cleanup1005-native-build.log,
.tmp/cleanup1005-app-build.log, .tmp/cleanup1005-app-files.log,
.tmp/cleanup1005-check-final.log and .tmp/cleanup1005-browser.log.
Initial fixture failures remain in .tmp/cleanup1005-focused.log and
.tmp/cleanup1005-diagnosis.log. All processes are terminal.

Native format now has no old-workbook imports or historical native implementation.
Historical clipboard MIME support remains intentionally separate. The remaining
direct old-engine imports outside its own package are two runtime oracle files
and fifteen XLSX test/fixture files. Their retirement, broader adapter/product
audit and fresh full acceptance remain open. Full checkpoint remains 996.
Performance optimization and threshold changes remain deferred.

## Cleanup 1006 — retire runtime's live old-engine oracles

Captured outputs from the original old-engine implementations before changing the
callers: 28 formula cases with all 336 value/spill cells, and all 1,560 wildcard
replacement input/option combinations. The two runtime tests now compare current
behavior against these fixed JSON references and reject loading the old package.
Original input matrices, literal replacement strings and budget assertions remain.
The separate equal-value formula dependency/history regression remains unchanged;
runtimes are disposed in finally blocks. Removed the runtime package's old-engine
devDependency and its lockfile entry.

Original test/manifest sources and the capture generator are preserved in
workbook-runtime-oracle-retirement-1006.json. Fixtures live in runtime's test
fixtures directory. These finite historical references do not override explicit
correctness regressions or justify retaining old behavior when it is incorrect.

Validation: 31 focused tests / 2 files and all 3,894 runtime tests / 807 files pass.
The initial build caught an inferred JSON union without a spill property on every
variant; checking property presence fixes typing without changing expectations.
Runtime build and root checks pass (871 reviewed evidence dispositions). Logs:
.tmp/cleanup1006-focused.log, .tmp/cleanup1006-runtime-tests.log,
.tmp/cleanup1006-runtime-build-final.log and .tmp/cleanup1006-check.log.

Fifteen XLSX test/fixture consumers of the old engine remain, along with the
broader product/adapter audit and fresh full acceptance. Full checkpoint remains
996. No performance optimization or budget changes were made.

## Cleanup 1007 — fixed XLSX import regression inputs

Removed old-engine fixture construction from runtime-xlsx-import.test.ts and
runtime-xlsx-table-content.test.ts. Captured the original inputs as XLSX bytes:
stale formula cache 999 (must recalculate to 12), division error, fixed Pivot
source/owners/record, and conflicting table definitions versus explicit cells.
All original assertions remain, including complete exported/imported cell equality
and total-definition loss diagnostics. Added an assertion that the source cache
really is stale, negative old-engine mocks, and disposal of reloaded runtimes.

The original sources/initial generator are archived in
workbook-xlsx-import-fixture-retirement-1007.json. The first capture lacked the
original Vitest full formula registration and produced a NAME error cache for
SUBTOTAL; the unchanged equality assertion caught this. Recaptured with the exact
original setup; corrected generator/setup/byte hashes are archived in
workbook-xlsx-import-fixture-capture-1007.json. JSON base64 containers preserve
those exact bytes without introducing a Node dependency to package source tests.
Fixture provenance is recorded beside the inputs. No product algorithm changed.

Validation: all 171 bridge tests / 31 files pass, package build and root checks
pass. Initial capture and test-only Node typing failures were corrected without
weakening assertions. Logs: .tmp/cleanup1007-xlsx-tests-final.log,
.tmp/cleanup1007-build-final.log and .tmp/cleanup1007-check.log.
Thirteen direct old-engine XLSX test/fixture consumers remain. Broader product
and adapter audit, old-engine retirement and fresh full acceptance remain open;
full checkpoint is still 996. No performance optimization or budget changes.

## Cleanup 1008 — fixed chart export loss oracles

Removed live old-engine construction from runtime-xlsx-loss-parity.test.ts. The
five original authored chart cases now use captured independent XLSX bytes and
warning records: nonnumeric Scatter fallback categories, missing Bubble Y,
missing Bubble size, omitted Bubble labels and excess Pie series. All authored
inputs and original assertions remain, including entire parsed document/warning
equality, actual OOXML chart counts, single Pie series, retained snapshot identity
and unchanged authored chart. The test rejects loading the old engine and checks
that the fixture case inventory matches the original matrix.

Original test, exact capture generator and formula setup are archived in
workbook-xlsx-chart-loss-retirement-1008.json with the fixture digest. Base64 JSON
keeps the independent exported bytes; it is not derived from the current runtime.
No production algorithm, warning, test budget or acceptance threshold changed.

Validation: all 171 bridge tests / 31 files, bridge build and root checks pass.
Logs: .tmp/cleanup1008-xlsx-tests.log, .tmp/cleanup1008-build.log and
.tmp/cleanup1008-check.log. Twelve direct XLSX old-engine test/fixture consumers
remain, including the shared adapter comparison helper and structural round-trip
fixtures. Broader product/adapter audit and fresh full acceptance remain open;
full checkpoint remains 996. Performance optimization stays deferred.

## Cleanup 1009 — current-runtime structural chart export

Migrated both original seeded XLSX structural chart cases from old-engine methods
to current runtime commands. Seeds 0x1a2b3c4d and 0x8badf00d, PRNG, grid sizes,
authored Bubble categories/X/Y/sizes, series/title/axis label references and
insert-before/rename/reorder sequence remain. Current runtime export feeds the
same original assertions for warnings, sheet ordering/ownership and every
supported imported reference; omitted Bubble categories still require the exact
warning. Added an explicit one-position reference shift assertion to prevent an
unchanged chart from satisfying the round trip.

Current runtime XLSX import and strict reload additionally verify one series with
X=[1,2,3], Y=[10,20,30], sizes=[100,200,300], complete document reload equality,
retained source snapshot identity/document and runtime disposal. Original source
is archived in workbook-xlsx-structural-retirement-1009.json. The new test rejects
loading the old engine. No product implementation or resource budget changed.

Validation: all 171 bridge tests / 31 files pass; the final stronger reload/value
assertions also pass in both focused cases. Bridge build and root checks pass.
The initial build identified the runtime's range-or-areas reference union; the
comparison helper now accepts that shape and explicitly requires a range for
these original contiguous fixtures. Logs: .tmp/cleanup1009-xlsx-tests.log,
.tmp/cleanup1009-focused-final.log, .tmp/cleanup1009-build-final.log,
.tmp/cleanup1009-check.log. Eleven direct XLSX old-engine consumers remain;
broader product/adapter audit and fresh full acceptance remain open. Full
checkpoint remains 996. Performance optimization remains deferred.

## Cleanup 1010 — current-runtime cross-sheet range move

Migrated the original XLSX range-move scenario to current runtime commands for
cell writes, links, names, validation, chart creation and range.move. Removed
old-engine transfer-payload/write/metadata-plan assembly. The original 4x4 source
block moves from Inputs A1:D4 to Report D5:G8; original expected external/internal
formulas, hyperlink, named range, validation source, Bubble role/name references,
chart ownership and exact omitted-category warning remain asserted.

Added source clearing and source snapshot/document ownership checks, plus current
XLSX import/strict reload. Reload proves formula results 15 and 226, Bubble
X=[1,2,3], Y=[10,20,15], sizes=[25,100,50], and complete document preservation.
Both runtimes are disposed. The test rejects old-engine loading. Original fixture
and assertions are archived in workbook-xlsx-range-move-retirement-1010.json.

Initial fixture issues were corrected without changing product logic: absent
runtime cells are undefined; the codec read helper uses XlsxBridgeDocument; and
export receives the same full formula packs as the authoring/import runtimes.
Validation: all 171 bridge tests / 31 files, bridge build and root checks pass.
Logs: .tmp/cleanup1010-xlsx-tests-final.log, .tmp/cleanup1010-build-final.log and
.tmp/cleanup1010-check.log. Ten direct XLSX old-engine consumers remain, plus
broader product/adapter audit and fresh full acceptance. Full checkpoint remains
996. Performance optimization and budget changes remain deferred.

## Cleanup/correctness 1011 — deletion export and relocated Pivot sources

Migrated both original XLSX Delete Cells Shift Up/Left cases to current runtime
commands, retaining original thread IDs/content, formatting, border, link/note,
validation, CF, names, printing, dependent formulas, Pivot IDs/source fields and
chart ownership assertions. Added strict runtime import/reload, formula/chart
value 42, Pivot source records, source identity/document checks and disposal.
Original test source is archived in workbook-xlsx-delete-retirement-1011.json.

Both unchanged Pivot range assertions failed: authored source coordinates had
moved, but XLSX export used the old coordinates in the manual result capture.
Export now uses the current authored range location when field identities and
range dimensions match the capture, while preserving captured records, result,
layout and definition. This fixes refresh destinations after source relocation
without refreshing a manual result. Added independent same-sheet/cross-sheet
regressions with current source value 99, retained displayed total 10, and exact
new source coordinates. Different schemas/shapes and other nested adapter losses
remain part of the broader adapter audit; this does not establish their safety.

Validation: both migrated deletion cases and all 173 bridge tests / 32 files,
bridge build and root checks pass. Logs: .tmp/cleanup1011-focused.log (original
failure), .tmp/cleanup1011-focused-fixed.log, .tmp/cleanup1011-xlsx-tests-verified.log,
.tmp/cleanup1011-build-verified.log and .tmp/cleanup1011-check.log. Nine direct XLSX
old-engine consumers remain. Cut-insertion migration, broader product/adapter
audit and fresh full acceptance remain open. Full checkpoint remains 996.
The new manual-cache fixture explicitly disables repeated item labels, matching
its no-warning expectation; the initial default emitted the existing label-layout
warning. The retained total is checked in the standalone XLSX cell model because
the bridge importer removes generated Pivot cells before reconstructing reports.
The additional source-field comparison is recorded in deferred performance;
no optimization or threshold changes were made.

## Cleanup 1012 — current-runtime XLSX cut insertion

Migrated both original down/right XLSX cut-insertion fixtures from old-engine
transfer bundles to current range.move with targetPlacement insertCells. The
original 24x16 Inputs/Report/Audit workbook, 3x2 source/target block, occupied lane,
formulas, hyperlinks, named ranges, CF, range validation, fixed Pivot source/field
IDs and Bubble references remain. All original exported owner/reference/loss
assertions remain, including the exact Bubble-label warning and moved Pivot
source range. Current runtime additionally retains historical CF formula bindings;
the fixture asserts their presence and the existing exact binding-loss warning.
This explains the added diagnostic relative to the old-engine fixture rather than
suppressing it. The 1011 relocated Pivot export fix also covers these cases.

The same four warning coordinates are asserted through current semantic results:
behavior warn, constraint list, allowedValues East/West and the created target
rule ID. Old English message/code wrappers and incidental dv-2 allocation are
replaced by the semantic command contract. Full before/after undo/redo equality,
source identity/document preservation, current XLSX strict reload, audit value
Eastlane-4-4 and the original moved arithmetic formula's VALUE error are checked.
All runtimes are disposed and the test rejects loading the old engine. Original
source is archived in workbook-xlsx-insert-cut-retirement-1012.json.

Validation: all 173 bridge tests / 32 files, bridge build and root checks pass.
Logs: .tmp/cleanup1012-xlsx-tests-final.log, .tmp/cleanup1012-build-final.log and
.tmp/cleanup1012-check-final.log. Eight direct old-engine XLSX consumers remain: general
workbook/codec/adapter suites, shared adapter oracle, chart matrix, Pivot suite,
external interoperability and the legacy document type contract. Their review,
broader product/adapter audit and fresh full acceptance remain open. Full checkpoint
remains 996. No product algorithm or performance budget changed this increment.

## Cleanup 1013 — current public XLSX adapter contract

Migrated the adapter byte-flow smoke test to the public runtime adapter. The
original literal adapter round trip and empty import diagnostics remain, with
export diagnostics, ZIP signature, unchanged input bytes/source snapshot/document,
strict runtime reload and disposal checks added. Negative module mocking prevents
a hidden old-engine dependency.

Replaced old-engine type equality dependencies with direct contracts for the
current public runtime adapter: parser output and serializer input are the
canonical snapshot document, and adapter import/export satisfy WorkbookFormatAdapter.
The codec/compatibility adapter remains checked against XlsxBridgeDocument, with
its Pivot definition checked against the owning Pivot package. Historical engine
class/type equality is retired; bridge shape and current public boundary checks
remain. Original sources are archived in workbook-xlsx-contract-retirement-1013.json.
No production behavior, schema, package export or performance threshold changed.

Validation: all 174 bridge tests / 32 files, bridge build (including the type
assertions) and root checks pass. Logs: .tmp/cleanup1013-xlsx-tests.log,
.tmp/cleanup1013-build.log and .tmp/cleanup1013-check.log. Six direct old-engine
XLSX consumers remain: public workbook suite, shared adapter oracle, general codec,
chart matrix, Pivot suite and external interoperability. Broader product/adapter
audit, old-engine retirement and fresh full acceptance remain open. Full checkpoint
remains 996; performance optimization remains deferred.

## Cleanup 1014 — current-runtime public XLSX workbook suite

Migrated all four public workbook tests to current runtime commands and export.
The core grid preserves Revenue, 12.5/7.5/SUM=20, complete original header and
currency formatting, merge, dimensions, hidden axes and frozen panes. Its reload
uses the current strict runtime loader. Annotation input preserves original link,
note, person/comment IDs, timestamp and text. Font XML child-order checks remain.
Empty/non-ZIP/50MiB+1 rejection and the mutated A1:A100001 named-range bounds test
remain against both the codec and current adapter, without relaxed limits.

The two original shared-oracle calls are replaced with captured independent
old-engine re-export bytes using the same parse/reload/export sequence. Complete
parsed documents, warnings/diagnostics, input bytes and imported document ownership
remain compared. Original source, capture generator and fixture digest are in
workbook-xlsx-public-retirement-1014.json. Fixture documentation records provenance.
Tests reject old-engine loading and dispose all authored/reloaded runtimes.
No product implementation, format policy or performance budget changed.

Validation: all four focused tests and all 174 bridge tests / 32 files pass;
bridge build and root checks pass. Logs: .tmp/cleanup1014-focused.log,
.tmp/cleanup1014-xlsx-tests.log, .tmp/cleanup1014-build.log and
.tmp/cleanup1014-check.log. Five direct old-engine XLSX consumers remain: shared
adapter oracle, general codec, chart matrix, Pivot suite and external interop.
Broader product/adapter audit, old-engine retirement and fresh full acceptance
remain open. Full checkpoint remains 996; performance optimization stays deferred.

## Cleanup 1015 — current-runtime chart compatibility matrix

Migrated range and Pivot chart authoring in the nine-case XLSX matrix to current
runtime commands. Original source data, categories, styles, chart roles, Pivot
source/field IDs, definition and report placement remain. The full original
expected matrix is unchanged: Doughnut rings/styles, Pie import/export first-series
normalization, numeric/nonnumeric Scatter fallback, logarithm-base normalization
and inclusive endpoints, semantic column PivotChart and omitted Scatter PivotChart.
An AST comparison against the archived original verifies all nine names, families,
directions, dispositions, detail objects and warning records byte-for-byte.

Each imported fixture now additionally passes current runtime import and strict
reload with equal diagnostics and unchanged source bytes. Each export checks
retained source snapshot/document ownership. All runtimes are disposed, including
fixed-source fixture reloads, and old-engine loading is rejected. Original source
is archived in workbook-xlsx-chart-matrix-retirement-1015.json. No product code,
format policy, expected warning or performance budget changed.

Validation: all nine focused cases and all 174 bridge tests / 32 files pass;
bridge build and root checks pass. Logs: .tmp/cleanup1015-focused.log,
.tmp/cleanup1015-inventory.log, .tmp/cleanup1015-xlsx-tests.log,
.tmp/cleanup1015-build.log and .tmp/cleanup1015-check.log. Four direct old-engine
XLSX consumers remain: shared adapter oracle, general codec, Pivot suite and
external interoperability. Broader product/adapter audit, old-engine retirement
and fresh full acceptance remain open. Full checkpoint remains 996; performance
optimization stays deferred.

## Cleanup 1016 — captured shared adapter oracle

Retired the shared codec/Pivot adapter helper's live old-engine reload/export.
Captured all 59 invocations across 56 call sites, preserving loop variants and
complete input/output XLSX bytes, exact export warnings and additional diagnostic
expectations. Capture ran the original independently recalculated old-engine path;
all 67 caller tests passed. An initial exclusive-write capture caught repeated
loop invocations; the successful capture gives each occurrence a separate record.
No original test or assertion was skipped to accommodate the capture.

The helper now finds a reference by stable call label and complete decoded input,
rejects unknown/changed input, and retains every original full-document, warning,
diagnostic and input-byte/imported-document ownership comparison. Both caller
files are byte-identical to their originals after removing only the inserted
reference labels. No current-runtime output was used to generate the oracle.
Original sources are archived in workbook-xlsx-shared-oracle-retirement-1016.json;
successful instrumentation, inventory and fixture digest are archived in
workbook-xlsx-shared-oracle-capture-1016.json. Fixture provenance is documented.

Validation: capture 67 tests / 2 files; all 174 bridge tests / 32 files, bridge
build and root checks pass. Logs: .tmp/cleanup1016-capture-final.log,
.tmp/cleanup1016-xlsx-tests.log, .tmp/cleanup1016-build.log and
.tmp/cleanup1016-check.log. Three direct old-engine XLSX consumers remain: general
codec, Pivot suite and external interoperability. Broader product/adapter audit,
old-engine retirement and fresh full acceptance remain open. Full checkpoint
remains 996. No product algorithm, performance budget or threshold changed.

## Cleanup 1017 — current-runtime Pivot suite fixtures

Removed all old-engine use from the 20-case SpreadsheetML Pivot suite. Imported
report extent is checked through current pivotReports; semantic-series filtering
uses current Pivot definition/chart/write/refresh commands; year/quarter grouping
uses current date input, explicit manual refresh and definition commands. All
other hand-authored OOXML/codec fixtures, definition/cache/layout/warning assertions
and captured full-document oracle calls remain intact. Tests reject old-engine
loading and dispose all loaded runtimes.

Original source is archived in workbook-xlsx-pivot-retirement-1017.json. Migration
checks caught fixture API/configuration differences, which were corrected:
chart updates exclude object identity fields and detach readonly snapshot data
into command definitions; manual date grouping refreshes after
new dates replace text; original PivotChart anchor 360x240 and visible report title
are explicitly authored. The independent reference caught the anchor/title drift;
its inputs/outputs and assertions were not altered to accommodate the migration.
The final chart command uses a plain-data copy; an unavailable detach helper
import was removed during validation. No production algorithm, XLSX guarantee or
resource budget changed.

Validation: all 174 bridge tests / 32 files pass, including all 20 Pivot cases;
bridge build and root checks pass. Logs: .tmp/cleanup1017-xlsx-tests.log,
.tmp/cleanup1017-build-verified.log, .tmp/cleanup1017-pivot-verified.log and
.tmp/cleanup1017-check.log. Initial fixture failures
and exact reference differences remain in .tmp/cleanup1017-focused.log,
.tmp/cleanup1017-diagnosis.log and .tmp/cleanup1017-reference-diff.log. Two direct
old-engine XLSX consumers remain: the general codec suite and external interop.
Broader product/adapter audit, old-engine retirement and fresh full acceptance
remain open. Full checkpoint remains 996; performance optimization is deferred.

## Cleanup 1018 — current external annotation fixtures

Migrated external-consumer note and threaded-comment workbooks to current runtime
commands/export. Original sheet names, literal value, multiline Unicode note,
empty-cell note, person IDs/metadata, comment IDs/timestamps, mention, completion
and reply are retained. The shared builder checks source identity/document
preservation and disposes its runtime. Two regular bridge regressions verify
complete annotation round trips while rejecting old-engine loading. Original
external-suite source is archived in
workbook-xlsx-interop-annotations-retirement-1018.json.

The external run exposed an existing shared chart-fixture setup assertion that
expected no warnings despite authoring multi-series Pie and explicit Bubble
labels. It now requires the exact two losses already specified by the unchanged
chart compatibility matrix; chart inputs and external assertions are unchanged.
No production algorithm, limits or consumer checks were relaxed.

Local validation: all 176 bridge tests / 33 files, bridge build and root checks
pass. Logs: .tmp/cleanup1018-xlsx-tests.log, .tmp/cleanup1018-build.log and
.tmp/cleanup1018-check.log. The first external run's setup failure is retained in
.tmp/cleanup1018-external.log. Two direct old-engine consumers remain; this
increment migrates two fixture groups within the external suite, not the whole
file. Remaining fixture groups, general codec migration, broader product/adapter
audit and fresh full acceptance remain open. Full checkpoint remains 996.
Performance optimization remains deferred.

External validation also passes: Microsoft Open XML SDK validates all authored
suite workbooks; LibreOffice opens/resaves the migrated notes and threaded-comment
workbooks with the original assertions. Selected run: 3 passed / 11 unselected,
no timeout changes (.tmp/cleanup1018-external-final.log). This proves the selected
external flows, not a complete 14-test external-suite run.

## Cleanup 1019 — current external validation and hyperlink fixtures

Migrated the external validation/hyperlink fixture groups to current runtime
commands. Original sheet names, numeric whole-number >0 rule, cross-sheet list
range and Draft/Approved/Rejected values remain. Link inputs retain external URL,
tooltip/display, cross-sheet B3:C4 range, named destination C5 and destination
values. The shared builder verifies source identity/document preservation and
disposes its runtime. Two regular bridge tests verify rule semantics/owners,
lookup values, exact link metadata and named target while blocking old-engine
loading. Original external-suite source is archived in
workbook-xlsx-interop-links-validation-retirement-1019.json. Existing external
assertions and timeouts are unchanged; no production algorithm changed.

Validation: all 178 bridge tests / 34 files, bridge build and root checks pass.
Microsoft Open XML SDK validation and selected LibreOffice hyperlink/validation
round trips pass: 3 selected tests, 11 unselected. Logs:
.tmp/cleanup1019-xlsx-tests.log, .tmp/cleanup1019-build.log,
.tmp/cleanup1019-check.log and .tmp/cleanup1019-external.log. This is selected
external validation, not the full 14-test external suite. Two direct old-engine
consumers remain while other external fixture groups and the general codec are
migrated. Broader product/adapter audit and fresh full acceptance remain open;
full checkpoint remains 996. Performance optimization stays deferred.

## Cleanup 1020 — current external print/protection fixtures

Migrated external print-settings and worksheet/cell-protection fixture groups to
current runtime commands. Original A3 landscape/narrow/fit-width settings, two
print areas, repeated headers, manual breaks, gridlines/headings and header/footer
content remain. Protection retains original permissions, OpenInputs range, unlocked
literal and locked hidden formula. Builders preserve source identity/document and
dispose runtimes; local tests reject old-engine loading and compare complete print
settings plus protection metadata/calculated value. Original suite source is
archived in workbook-xlsx-interop-print-protection-retirement-1020.json.

All 180 bridge tests / 35 files pass. Microsoft Open XML SDK validation and both
selected LibreOffice print/protection round trips pass (3 selected, 11 unselected)
with unchanged assertions/timeouts. Logs: .tmp/cleanup1020-xlsx-tests.log and
.tmp/cleanup1020-external.log. Remaining external groups and general codec migration
still leave two direct old-engine consumers. Broader product/adapter audit and
fresh full acceptance remain open; full checkpoint remains 996. No production
algorithm, format guarantee or performance budget changed.

Bridge build and root checks also pass (.tmp/cleanup1020-build.log and
.tmp/cleanup1020-check.log); git diff --check is clean.

## Cleanup 1021 — current external image fixture

Replaced the external image fixture's empty old-engine document plus sheetObjects
mutation with current image.create and runtime XLSX export. Exact PNG bytes,
name/title/description, B2 anchor, offsets 6/8, dimensions 128x96 and z-index 1
remain. Runtime allocates the internal object ID; XLSX already remaps it. Builder
checks source identity/document preservation and disposes its runtime. A local
regression blocks old-engine loading, verifies complete payload/placement and
strictly reloads the imported current document. Original external-suite source is
archived in workbook-xlsx-interop-image-retirement-1021.json.

All 181 bridge tests / 36 files pass. Microsoft Open XML SDK validation and the
original LibreOffice embedded-image check pass (2 selected, 12 unselected), with
unchanged external assertions/timeouts. Logs: .tmp/cleanup1021-xlsx-tests.log and
.tmp/cleanup1021-external.log. This does not establish a full external-suite pass.
Core grid, chart and date-grouping/external reload fixtures plus general codec
migration remain; two direct old-engine consumers persist. Broader product/adapter
audit and fresh full acceptance are open. Full checkpoint remains 996. No product
algorithm, format guarantee or performance budget changed.

Bridge build and root checks pass (.tmp/cleanup1021-build.log and
.tmp/cleanup1021-check.log); git diff --check is clean.


## Cleanup 1022 — external chart fixture uses current runtime

Moved the eight-family external chart authoring fixture into
`runtime-interop-charts.ts` using current sheet/cell/chart commands and runtime
XLSX export. Original chart specification literals, anchors, combination charts,
secondary axes, style settings, theme manipulation and external assertions remain.
Explicit showTitle and zIndex preserve previously implicit authoring defaults.
The original suite source and SHA-256 are archived in
`workbook-xlsx-interop-chart-retirement-1022.json`.

The new local regression rejects old-engine loading and checks exact export
warnings, chart families/anchors/titles, imported ranges and explicit XY sources,
combination axes, line styling and strict current-runtime reload. Pie's first-
series-only range and imported explicit XY series follow established XLSX
behavior; initial test expectations incorrectly assumed every imported family
retained a full shared source and were corrected. No product code changed.

All 182 bridge tests / 37 files, bridge build and root checks pass. Microsoft
Open XML SDK validation and the original LibreOffice eight-family chart check
pass (2 selected, 12 unselected), with unchanged assertions and timeouts. Logs:
`.tmp/cleanup1022-xlsx-tests-final.log`, `.tmp/cleanup1022-build-verified.log`,
`.tmp/cleanup1022-check.log`, `.tmp/cleanup1022-external.log`.
Core grid, date-grouping and external Pivot reload fixtures plus general codec
migration remain. This is not a full external-suite or broad acceptance pass;
full acceptance checkpoint remains 996. Performance optimization stays deferred;
no performance target or product algorithm changed.

The final build also caught optional imported chart definitions in the new test;
an explicit missing-definition guard fixes the typing and asserts that invariant.
The focused final regression is logged in `.tmp/cleanup1022-chart-verified.log`.


## Cleanup 1023 — external Pivot authoring and reload use current runtime

Replaced the external date-grouping fixture's old-engine mutation with current
XLSX import, strict runtime load, cell writes, explicit Pivot refresh and semantic
Pivot definition update. The original four dates and year/quarter grouping remain;
manual and numeric standalone codec fixtures are unchanged. Export checks source
snapshot/document ownership and disposes the runtime. The original external suite
source and SHA-256 are retained in
`workbook-xlsx-interop-pivot-retirement-1023.json`.

LibreOffice Pivot reimport now strictly loads the current document and checks that
the named report exists with a defined, non-null report range, then disposes the
runtime. This strengthens the former `not.toBeNull()` assertion, which could also
accept an undefined report. Existing external conversion commands/timeouts remain.
The local regression rejects old-engine imports and checks input-byte ownership,
year/quarter cache field metadata, exported definition, strict reload and report
presence.

All 183 bridge tests / 38 files, bridge build and root checks pass. Microsoft Open
XML SDK validation of all authored fixtures and the selected LibreOffice Pivot
round trip pass (2 selected, 12 unselected). Logs: `.tmp/cleanup1023-xlsx-tests.log`,
`.tmp/cleanup1023-build.log`, `.tmp/cleanup1023-check.log`, and
`.tmp/cleanup1023-external.log`. This is not a full external-suite pass.
Only core-grid setup still uses SpreadsheetEngine in this external suite; the
separate general codec suite also remains. Broader product/adapter audit and fresh
full acceptance remain open, with full checkpoint still 996. No product algorithm
or performance budget changed; performance optimization stays deferred.


## Cleanup 1024 — external core fixture completes suite migration

The external interoperability suite no longer imports SpreadsheetEngine. Core-grid
setup now uses current runtime commands with the full formula pack for SUM,
SEQUENCE and table totals. Preserved inputs, formatting, dimensions, manual
visibility, borders, freeze panes, sorted/filtered table, range filter, outlines,
custom colors, names, hidden Archive sheet and all four conditional formats.
Authored rule/group IDs are current runtime allocations; spreadsheet meaning and
all original external assertions/timeouts remain. Original source and SHA-256:
`workbook-xlsx-interop-core-retirement-1024.json`.

The new local regression rejects old-engine loading, checks export ownership and
strict reload, and verifies cached formulas/spills, sorted cells, filters, table
totals, outlines, colors, conditional formats and border. Local expected output
uses codec normalization: equals stays equals until LibreOffice resaves it as
oneOf; color-scale default bounds are implicit and its minimum-color fallback
format is retained. Initial assertions confusing these representations were
corrected; product code was not changed.

All 184 bridge tests / 39 files pass (`.tmp/cleanup1024-xlsx-tests-final.log`).
The full external suite passes: 14/14 tests, no skips
(`.tmp/cleanup1024-external.log`), including Microsoft Open XML SDK validation and
all original LibreOffice feature round trips. Root checks pass with 871/871
reviewed evidence (`.tmp/cleanup1024-check.log`). Bridge build is recorded in
`.tmp/cleanup1024-build-final.log`; git diff --check is clean.

A current source import search outside retired workbook/engine-next packages
finds only `xlsx-codec.test.ts` still importing @msheet/workbook. Its migration,
package retirement, wider product/adapter audit and fresh full acceptance remain
open. Full acceptance checkpoint remains 996. No performance budget changed and
performance optimization remains deferred.


## Cleanup 1025 — codec metadata setup retirement

Removed 11 of 45 old-engine constructions in the remaining general codec suite.
Palette, tab-color, nested-outline, note and threaded-comment tests now author
through current runtime commands and export. Runtimes are disposed after each
test. Image/malformed image and three conditional-format codec cases now clone
an independently captured original empty bridge document rather than constructing
an engine solely to obtain a mutable format fixture. The legacy explicitly scoped
named-hyperlink test now declares that legacy input directly, preserving its
binding-loss warning and range fallback assertion.

The fixed empty document, capture script and hashes have recorded provenance in
`workbook-xlsx-codec-metadata-retirement-1025.json` and fixture documentation.
All captured parity call labels and independent oracle outputs are unchanged.
The oracle's complete input comparison passes, so migrated authored metadata
continues to exercise the original decoded input rather than a narrowed variant.

All 184 bridge tests / 39 files pass (`.tmp/cleanup1025-xlsx-tests-final.log`).
Bridge build and root checks pass (`.tmp/cleanup1025-build-final.log`,
`.tmp/cleanup1025-check.log`); git diff --check is clean. The full external suite
passed in 1024 and has not changed. Remaining codec table/filter, validation,
print/protection, chart and general grid/array setup still needs migration (34
old-engine constructions). Package retirement and full product/adapter acceptance
remain open. Full acceptance checkpoint stays 996; performance optimization and
budgets are unchanged.


## Cleanup 1026 — codec settings, hyperlinks and validation

Migrated five additional codec fixtures to current commands/export: hyperlink
metadata and targets, complete print settings, worksheet/cell protection,
checkbox approximation, and ten supported validation cases (literal/same-sheet/
cross-sheet/named lists, integer/decimal/date/time/text-length constraints and a
custom formula). Original messages, limits, ranges, formulas and warning/format
assertions remain. Protection permissions use explicit existing defaults. Original
suite source and SHA-256 are archived in
`workbook-xlsx-codec-settings-retirement-1026.json`.

Current formula validation definitions use explicit A6/A10 anchors that the old
engine supplied implicitly. The local semantic comparison accounts for the
codec's redundant literal-list values alias; the independent captured full-input
and full-output comparisons remain unchanged and pass. Initial missing-anchor
and representation-mismatch failures were corrected in test setup/projection,
without product changes or altered oracle data.

All 184 bridge tests / 39 files, bridge build and root checks pass. Logs:
`.tmp/cleanup1026-xlsx-tests-complete.log`, `.tmp/cleanup1026-build-complete.log`,
`.tmp/cleanup1026-check.log`. git diff --check is clean. All original reference
call labels remain, and old-engine constructions fall from 34 to 29. The unchanged
external suite's latest full pass remains 1024. Table/filter, chart, grid/array
codec migration, package retirement and broad product/adapter acceptance remain
open; full acceptance checkpoint remains 996. Performance work is deferred and
budgets are unchanged.


## Cleanup 1027 — codec table/filter seeds and dynamic arrays

Removed three more old-engine constructions. The dynamic-array fixture now uses
current cells.write and export with the full formula pack; it checks the live
spill anchor before export and retains all original metadata/XML/cache assertions.

The table/filter fixtures intentionally manipulate format-neutral bridge data:
a custom total definition without a corresponding cell, calculated-column
content overrides, filter/sort metadata and independently persisted filtered rows.
Captured their exact pre-mutation original documents as fixed JSON inputs, with
full provenance/hashes in `workbook-xlsx-codec-table-retirement-1027.json` and
`workbook-xlsx-codec-table-capture-1027.json`. Both original tests passed during
capture. Clone helpers preserve per-test ownership; every raw mutation, warning
expectation and captured parity call remains unchanged.

All 184 bridge tests / 39 files, bridge build and root checks pass:
`.tmp/cleanup1027-xlsx-tests.log`, `.tmp/cleanup1027-build.log`,
`.tmp/cleanup1027-check.log`. git diff --check is clean. Original independent
captured input/output comparisons still pass. Remaining old-engine constructions
fall from 29 to 26, in chart and general-grid codec tests. Package retirement,
product/adapter audit and broad acceptance remain open. External full pass remains
1024 and full acceptance checkpoint remains 996. No performance optimization or
budget change was made.


## Cleanup 1028 — thirteen codec chart fixtures use current commands

Migrated range Line, numeric/non-numeric Scatter fallback, independent Bubble
roles, colorless Bubble fill, headerless implicit Bubble roles, category-label
loss, implicit vertical/transposed Bubble mapping, visibility/legend defaults,
combo/secondary-axis, concentric Doughnut and first-series-only Pie authoring to
current cells.write/chart.create/export. Existing source ranges, series/style
literals, warning expectations, XML assertions and captured parity calls remain.
Previously implicit chart names, z-index, showTitle and partial-anchor defaults
are explicit in the authored command definitions. Runtimes use the shared
per-test disposal hook.

Original source/SHA-256 is archived in
`workbook-xlsx-codec-chart-retirement-1028.json`. All 184 bridge tests / 39 files
pass with unchanged independently captured full input/output comparisons; build
and root checks pass. Logs: `.tmp/cleanup1028-xlsx-tests.log`,
`.tmp/cleanup1028-build.log`, `.tmp/cleanup1028-check.log`.
`git diff --check` is clean. Old-engine constructions fall from 26 to 13.

Remaining codec work includes Bubble resolved-data/reload, cross-sheet metadata,
multiple missing-role charts, logarithmic bases and general grid setup. Package
retirement, wider product/adapter audit and fresh full acceptance are still open.
External full pass remains 1024, full acceptance checkpoint remains 996. No product
algorithm, independent oracle or performance budget changed; optimization stays
deferred.


## Cleanup 1029 — remaining codec engine constructions retired

Migrated seven remaining Bubble fixtures, including four strict reloads, to
current commands/import/export. All original cross-sheet roles, horizontal role
formulas, dual-origin metadata, duplicate source-index styling, missing-role
warnings and first/second export checks remain. Current chartData assertions
retain the exact category strings and all X/Y/size triples using per-point read
models; missing-X checks now cover both source definitions and resolved points.
Strict imported runtimes are disposed through the test hook.

Also migrated the final logarithmic-axis and general-grid fixtures. Log bases
1.5/1001 still warn and normalize while 2/1000 remain unchanged. General grid
retains deterministic double export, formatting, dimensions, names/comments,
merges, hidden sheet, dates, booleans and formula/error assertions. No product
code or captured oracle changed. Original source and SHA-256 are archived in
`workbook-xlsx-codec-bubble-retirement-1029.json`.

The codec suite now has zero old-engine constructions (previously 13) and a
negative import guard. All captured parity labels remain unchanged. Source import
search across apps/packages excluding retired workbook/engine-next finds no
remaining direct @msheet/workbook imports. The workbook-xlsx devDependency still
exists and must be removed during package retirement; this source search alone
does not establish repository-wide retirement.

All 184 bridge tests / 39 files, bridge build and root checks pass:
`.tmp/cleanup1029-xlsx-tests-final.log`, `.tmp/cleanup1029-build-final.log`,
`.tmp/cleanup1029-check-final.log`. git diff --check is clean. The unchanged full
external suite's latest pass remains 1024. Package retirement, wider product/
adapter audit and fresh broad acceptance remain open; full checkpoint remains
996. Performance optimization remains deferred and budgets are unchanged.


## Cleanup 1030 — obsolete manifest dependency removed; consumer guard added

Removed workbook-xlsx's @msheet/workbook devDependency and regenerated the lock
with npm's offline package-lock-only mode, scripts/audit/network disabled. Verified
that the lockfile changes only that workspace's removed dependency. Original
manifest/lock contents and hashes are archived in
`workbook-dependency-retirement-1030.json`.

Root check now runs the existing TypeScript AST legacy import audit with
--check-consumers. It rejects external imports/exports (including type syntax,
dynamic import and require) and dependencies/devDependencies/peerDependencies/
optionalDependencies. It permits the old package's own three self-importing tests
until that package is retired. It does not claim to detect computed imports or
relative filesystem access. The full retained audit is
`workbook-legacy-consumer-audit-1030.json`: no manifest dependencies and three
self-imports only. Original audit/root script sources are archived in
`workbook-consumer-guard-retirement-1030.json`.

A temporary probe confirmed failure for a type import, dynamic deep import and
peer dependency; after its removal the guard passes
(`.tmp/cleanup1030-guard-probe.log`). All 184 bridge tests / 39 files, bridge build
and root checks pass (`.tmp/cleanup1030-xlsx-tests.log`,
`.tmp/cleanup1030-build.log`, `.tmp/cleanup1030-check.log`). git diff --check is clean.

Physical package retirement is still open: root build/test/build-report and
bench:pivot scripts refer to it; boundary/public-API rules and parity audit source
inventory also reference its files. These must be reconciled with a recoverable
archive before package removal, preserving evidence rather than silently losing
tests. Broader product/adapter audit and final acceptance remain open. External
full pass remains 1024 and full acceptance checkpoint 996. Performance work and
budgets are unchanged.


## Cleanup 1031 — obsolete workbook package archived and removed

Archived all 157 files (2,813,828 original bytes), including ignored files present
under the package, then verified every byte/hash against disk before removing
`packages/workbook`. No symlinks were present. Recoverable source archive:
`workbook-package-retirement-1031.json`; archive hash/count/recovery notes:
`workbook-package-retirement-manifest-1031.json`. Each entry retains original
relative path, base64 bytes, file mode and SHA-256. Recovery must validate bytes,
refuse existing destination files and restore only these recorded paths.

Parity inventory now reads the archived 58 test files / 871 declarations. Evidence
helper reads use archived originals where applicable; current replacement sources
continue to be read from disk. A new test verifies every frozen baseline source
hash and rejects corrupt or duplicate archive entries. All five evidence tests
pass, including existing changed/missing/duplicate-evidence rejection checks;
871/871 mappings remain reviewed. No baseline obligation or current replacement
assertion was dropped. Archive reads are evidence tooling, not executable product
imports.

Removed obsolete package-specific boundary/public-API rules and root build,
build-report and test commands. Session allowlists no longer admit the package.
The AST consumer guard now has no old-package self-import exemption. Removed the
old bench:pivot command; exact source/settings remain archived and its future
comparison is recorded in the deferred performance document. Offline lock
regeneration initially retained an extraneous record; removing that stale record
and regenerating again leaves only the retired workspace/link entries removed.
Original tooling/manifests are archived in `workbook-retirement-tooling-1031.json`.

Root checks pass (`.tmp/cleanup1031-check.log`), with zero old-package source
imports or manifest dependencies. All 184 bridge tests / 39 files pass
(`.tmp/cleanup1031-xlsx-tests.log`). The complete build result is recorded in
`.tmp/cleanup1031-build.log`. This does not yet establish a fresh all-workspace
or browser acceptance pass. Product/adapter audit and broad acceptance remain
open; prior full acceptance checkpoint remains 996. No optimization or budget
relaxation was performed.

The full root build completed successfully after retirement: 36 workspace build commands, including runtime parity typing and the production app. Existing Vite large-chunk warnings remain deferred; no thresholds were changed.
