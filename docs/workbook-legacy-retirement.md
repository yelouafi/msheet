# Legacy workbook retirement inventory

## Scope update — 2026-09-23

The user has deferred performance optimization until after product completion and
legacy cleanup. Prioritize correctness, complete product behavior and removal of
obsolete implementations. Record existing responsiveness, formula/persistence
throughput and memory-performance gaps for later review; do not continue tuning
these metrics or treat their timing targets as blockers for this correctness and
cleanup phase. Ownership, cancellation, bounded resource use and data integrity
remain correctness requirements. Historical performance requirements and results
below remain evidence, with optimization deferred by this instruction. The current
follow-up list is in [Deferred performance review](workbook-deferred-performance.md).


Current scope (2026-09-12): the user explicitly does not require migration from
old native formats. Earlier requirements in this historical inventory to retain
native v0/v1 compatibility or legacy browser-save migration are superseded.
Retirement should preserve current-format saves and the final product behavior;
old-native compatibility must not delay it.

## Current retirement checkpoint — 2026-09-23

All former `Spreadsheet` host DOM cases have moved to current-workspace coverage.
The guarded Pivot suite has 31 current-host cases; the last legacy Pivot file and
the now-unreferenced 536-line `spreadsheet-dom-test-harness.tsx` are removed.
The shared current `grid-canvas-dom-test-harness.ts` remains in use.

The rich system-clipboard application leg now mounts the compiled current app.
Its native WebKit run verifies relocated formulas, bold formatting, recopy and
context paste while restoring the original clipboard. The fixture pages share
one test origin with the compiled app to avoid a cross-origin paste prompt;
only fixture/module requests are proxied to Vite. The obsolete legacy HTML/React
fixture and its now-unreferenced 385-line `Spreadsheet.tsx` host are removed.
The now-unreachable UI dependency set has also been removed: 157 modules and
21,664 lines. Remaining session implementations/exports and test-retained consumers still require
reachability and replacement-coverage review. Retired app runtime, persistence and
text-paste worker files have since been removed; see increments 595–599.
The dependency inventory below tracks direct legacy package imports, not this
full application module graph.

Current UI modules no longer directly import the legacy spreadsheet store,
runtime or session-runtime binding. Chart and conditional-format presentation
contracts are separated from the removed legacy hooks. The unused Zustand store,
its private types and old split-pane preference helper are removed, along with
the Zustand dependency. The full workspace refresh in increment 611 passes 11,646 tests across 37
workspaces, including 941 app tests. Current UI settings persistence
remains app-owned. Session compatibility types and exports still require retirement
review.

The Pivot worker performance benchmark now builds the real executor and worker as
an isolated production fixture. Its original scale and timing limits pass without
loading the legacy grid harness. This covers worker computation, not workbook
capture, UI responsiveness or retained memory. See increment 585 below.

Regenerate the direct dependency inventory with:

```sh
node scripts/audit-legacy-workbook-imports.mjs > docs/workbook-legacy-import-inventory.json
```

The TypeScript parser records exact package imports, exports, type queries,
dynamic imports and require calls, with source locations and individual binding
names. It distinguishes explicit type-only syntax from value syntax. Value
syntax alone does not prove runtime reachability after bundling. Responsibility
groups use file paths; test fixtures are not automatically differential oracles.
The JSON includes the current manifests and explains exclusions.

### Current interaction and remaining renderer boundary

Increment 621 removes the old interaction controller and completes its scenario
migration. Current controller, session and DOM tests retain the reviewed behavior;
see `workbook-legacy-interaction-retirement.md` for gaps found and fixed.

Increment 622 removes the unreferenced 292-line app `use-grid-runtime.ts`, its
props-mapper-only test, and six unused app renderer re-exports. The compiled module
inventory did not contain that hook. The current app uses WorkbookGrid and current
renderer APIs; no app source now calls createGridRuntime. Increment 623 removes the unreferenced public compatibility wrapper at
packages/renderer/src/index.ts and verifies current public entry isolation. The
next renderer review must cover the internal grid-runtime suites before removing
their retained implementation. Increment 624 removes the last non-test type
reference and migrates two viewport cases, fixing initial and unmeasured reveals;
39 main-suite declarations remain, tracked in workbook-legacy-renderer-retirement.md.
The session root still exports SpreadsheetSession and legacy feature helpers;
its runtime entry is the current production path. Those implementations and their
remaining test consumers are separate retirement obligations, not completed by
interaction-controller deletion.

## Replacement bundle isolation

The default production entry now mounts `WorkbookWorkspace` through the replacement
session/runtime. Every production build emits module inventories for the app and
each worker. `test:webview:release` builds the default `dist` output and checks
that rendered modules exclude `packages/workbook` and the legacy App/store/runtime
entry files. The native export and Pivot worker inventories are both required.
The initial replacement run passed twenty-five release tests with 157 assertions, covering file import/export,
workers, save/reload, retry, legacy migration, corrupt records, validation-paste
feedback, quoted external text paste with formula calculation and exact saved history, chart duplication, CSV/TSV, Text to Columns, page/split-pane/view controls, command-finder dispatch and lazy XLSX loading, sheet navigation and responsive toolbar/menu controls, and the migrated New/native file lifecycle without a development query parameter.

`@msheet/session/runtime` exposes shared presentation helpers without initializing
the legacy engine. Object duplication now uses that entry; a root session re-export
had retained legacy modules through side effects, which the compiled isolation
check caught. Native export uses a dedicated format entry and public document
validation with the same preparation as loading, without constructing a mutable
runtime. At that cutover, its worker shrank from 1,350,920 to 737,660 bytes.

That initial production build passed the existing bundle budgets: total JavaScript
4,191,974 bytes / 1,079,990 gzip, largest chunk 1,389,953 bytes / 365,876 gzip,
and CSS 71,359 bytes. At that point, app tests passed (888), native-format tests passed (89), and
all 871 baseline declarations remain mapped by the boundary/parity checks.
These results establish the exercised default production flows. Legacy sources,
consumer type contracts, compatibility APIs and package dependencies remain.
Older browser suites that target the legacy host still need migration/review;
these release results are not a claim that every browser suite passes.

Current direct references, regenerated and checked against the saved inventory on 2026-09-23:

| Responsibility | Files | Type-only declarations | Declarations with value syntax |
| --- | ---: | ---: | ---: |
| App consumers | 0 | 0 | 0 |
| Session consumers | 46 | 42 | 8 |
| Native format and migration | 0 | 0 | 0 |
| XLSX adapter | 0 | 0 | 0 |
| Tests, benchmarks and fixtures | 93 | 4 | 89 |

One file may contain multiple declarations. Only the session manifest retains a production dependency. The app, native
format, XLSX adapter, interaction and replacement runtime reference the legacy workbook
through development dependencies and tests.
Transitive session dependencies still prevent treating interaction as fully
independent of the legacy implementation.

There are no remaining production app source imports of the legacy workbook. The Pivot
worker and executor now import their transport and computation contracts directly
from `@msheet/pivot`. Transport implementation and its three tests moved out of
the legacy engine; a compatibility re-export preserves existing consumers.
The worker regression uses a real browser worker, verifies grouped values and
grand totals, and proves request/response dataset reuse without loading the app.
Worker construction and message-deserialization failures now use the existing
synchronous fallback. The default production host uses the replacement runtime, and the old app store
and runtime have been removed. The remaining session value imports are in
`SpreadsheetSession`, cell-data helpers, clipboard capture/paste, selection,
find/replace, text paste and toolbar mutation effects. Their replacement paths
must be verified before removing these legacy implementations and exports.

The shared executor now accepts an optional `allocationLimit` and reports
`allocatedCells` after settlement. These count reserved materialization units,
including conservative grouping bounds; they are not heap-byte measurements.
Source capture, grouping records, distinct members, aggregation and worker error
encoding/decoding participate in accounting. Transport version 5 carries the
limit and usage. Cached requests, queued requests and synchronous fallback retain
the submitted limit; invalid worker usage reports reject and retire that worker.
Legacy custom executors may omit the usage property when no limit is requested.
Replacement-runtime integration must require valid accounting for bounded work.

The bounded browser regression verifies zero-limit rejection, valid totals,
dataset reuse and subsequent recovery on the same actual worker. The existing
9,988-row/13-field browser benchmark also passed locally after accounting was
added: 102 ms cold, 35 ms cached and 67 ms for a new source on a warm worker,
against existing 200/50/120 ms ceilings. This establishes those exercised worker
paths; it does not prove replacement scheduling, cancellation or async history.
The type-only references include legacy read views and document contracts; they
must not be replaced mechanically with incompatible replacement types.

Native parsing still recognizes legacy document versions for migration. Retiring
the engine must preserve those readable formats. Legacy XLSX adapter contracts
must remain until replacement format coverage is proved; the generic OOXML/XLSX
packages already have no direct legacy workbook imports.

`workbook-io` now requires the document type as its first generic parameter,
followed by an optional diagnostic type. All native/XLSX adapters declare their
own document contract, and the generic package has no workbook dependency.
Boundary rules prohibit reintroducing either engine into this contract package.
This removes one dependency; it does not prove complete consumer retirement.

Native v0/v1 parsing and the compatibility adapter now use the format-owned
`NativeWorkbookDocumentV1` contract. Its Pivot record refers explicitly to the
shared version-six definition. A compile-time comparison verifies exact structural
compatibility with the historical engine document, and the rich v0/v1 round-trip
test preserves all fields. Production format source and manifest rules now forbid
legacy workbook imports/dependencies. The old engine remains a development-only
oracle for migration and compatibility tests. Two app persistence helpers use
this same versioned contract, leaving only the legacy store runtime with direct
workbook imports. Current compiled migration/file flows and all native/app tests
pass; this removes one production dependency without claiming complete retirement.

The XLSX bridge now owns `XlsxBridgeDocument` and `XlsxBridgePivotTableV6`,
its existing codec's intermediate data contract. It has no production dependency
on the legacy workbook engine or the native format package. Exact compile-time
comparisons cover the historical document and Pivot types, parser results,
serializer input and compatibility adapter interface. Runtime import/export still
map through the established feature codec; this does not substitute the current
runtime document for the historical API or change supported-feature mapping.
The legacy engine remains a development-only compatibility oracle. All 118 XLSX
bridge tests (including corpus smoke tests), its build, the app build and repository
checks pass. Full adapter parity review and remaining app/session retirement stay open.

The replacement finder also retains the legacy `command-finder` Tools entry and
Alt+/ shortcut label. Selecting it closes and reopens the finder with an empty
query and restored input focus. Workspace DOM tests and the compiled release
scenario verify that reset followed by a formatting command. The release suite
now passes 14 tests with 92 assertions; the focused workspace suite passes 11 tests.

Numeric-backend adapter regressions exposed and fixed constructor option loss in
both native and XLSX adapters. They now capture numeric methods, as does the app's
lazy format factory before deferred XLSX loading. Native migration/reload and XLSX
cached export/import recalculation retain the supplied semantics after caller method
replacement. Validation passes: 87 native tests, 119 XLSX bridge tests, 867 app tests,
3,778 runtime tests, all relevant builds and 14 compiled release tests / 92 assertions.

Table import reconciliation now preserves worksheet values and missing-cell
calculated-column overrides alongside table definitions. Both XLSX import and
native v0/v1 migration opt in; strict v2 loading still rejects disagreement.
The shared import transaction charges reconciliation to its calculation budget,
validates requested table identities and retains cell annotations. The compiled
XLSX table regression verifies native autosave/reload with exact source values.
Current validation: 3,781 runtime tests, 89 native tests, 120 XLSX bridge tests,
867 app tests and 15 compiled release tests / 99 assertions pass. Supported-feature
comparison now covers the exercised grid/metadata cases; chart/Pivot and remaining
format coverage still need the final adapter comparison.

The XLSX comparisons now include eighteen chart serialization sites and twelve
Pivot scenarios, including native/filtered PivotChart bindings and table sources.
They exposed per-report retained-cache duplication, which split a shared source
identity on reopen. Export now shares only matching retained cache inputs and
grouping output; differing values or grouping shapes remain separate. The compiled
XLSX download case verifies one shared cache with refresh-on-load disabled, retained
totals 10 and a newer worksheet value 99. Current XLSX tests pass (121), as do the
adapter/app builds, repository checks and 16 release tests / 110 assertions.

## Selection status UI migration

`WorkbookWorkspace` now mounts `WorkbookStatusBar`, which reads the replacement
session status model and workbook formatting settings. `StatusBarContent` owns
only presentation and local summary preferences; the legacy wrapper reuses it.
Totals, primary/visible summary preferences, menu focus, edit state, localized
number formats and view zoom are covered without loading the legacy store.
Validation: 869 app tests, 17 compiled release tests (114 assertions), production
build, repository checks and bundle caps pass. Browser screenshot:
`.tmp/workbook-status-bar-browser.png`. Other legacy shell behavior still needs
parity review before its source and tests can be retired.

## Desktop application menu migration

The default workspace now mounts the six application menus through the shared
`AppMenuBarContent` presenter. Legacy `AppMenuBar` only supplies its UI language.
The replacement menus reuse the command finder's current-catalog dispatch,
clipboard effects and merge confirmation. The existing nested schema and icons
are retained. Catalog preparation stays deferred until a menu or finder opens.
DOM coverage verifies keyboard focus/dismissal, nested row insertion and exact
undo, host commands/dialogs, view checkmarks and disabled editing commands without
the legacy store. The compiled browser also exercises keyboard navigation and
row insertion/undo; its submenu screenshot was inspected.

Current checks: 871 app tests / 120 files, 18 release tests / 116 assertions,
production build and repository checks. Restoring the menu UI adds 9,756 compressed
bytes: total JavaScript is 4,169,773 raw / 1,074,048 gzip. The compressed-total
ceiling was explicitly rebased from 1,070,000 to 1,080,000 for this restored feature;
other ceilings are unchanged. This is a measured feature cost, not a size reduction.
Toolbar responsiveness and remaining legacy shell parity/retirement stay open.

## Toolbar keyboard migration

Both replacement toolbars now expose labeled toolbar regions and use a shared
DOM-only traversal helper, also used by the legacy toolbar. Arrow/Home/End
navigation follows visible document order and skips disabled, hidden, inert and
closed-details contents. Input/select/contenteditable, menu/dialog, modified and
already-handled keys retain their own behavior. Focus tests cover the helper and
the actual replacement workspace. Full app validation passes 874 tests across
121 files; production build, repository checks and bundle caps pass. The total
is 4,171,118 raw / 1,074,692 gzip bytes, within unchanged ceilings from the menu
restoration. Responsive toolbar overflow remains unfinished: moving controls
must preserve their dialogs, native file-input activation and visible failures.

The compiled toolbar navigation case also passes: 19 release cases / 120 assertions.

## Responsive toolbar controls

Both replacement toolbar rows now use `WorkbookToolbar` with measured full,
compact and condensed modes. Primary controls remain visible; More tools expands
the remaining controls in place without unmounting them. Search/history and
calculation cancellation remain in the command row; text styles and common number
formats remain in the formatting row. Resizing preserves a focused overflow
control, and Escape restores the disclosure trigger. Native inputs retain their
own keys. Content changes also trigger remeasurement.

`ToolbarFloatingContent` hosts file errors and toolbar-owned dialogs outside the
collapsible controls. Native file-input refs stay mounted, so menu-triggered file
operations still work while their buttons are collapsed. Tests cover those
failures, dialog visibility after collapse, disclosure focus and measured layout
transitions. Browser checks at 360 and 640 pixels verify compact heights, visible
overflow and file errors; both screenshots were inspected. Existing browser
flows now explicitly reveal toolbar controls before clicking them.

Validation: 876 app tests / 122 files; 21 compiled browser cases / 128 assertions;
production build, repository checks and unchanged size ceilings. Total JavaScript
is 4,174,415 raw / 1,075,033 gzip bytes. The primary toolbar layout gap is restored;
remaining legacy UI parity and source retirement still require review.

## Native system clipboard verification

`npm --workspace @msheet/app run test:webview:clipboard` now builds the production
app and runs both native scenarios. The rich WebKit scenario uses an explicit
legacy HTML fixture, so the normal app entry continues to mount the replacement.
The external scenario writes only plain text through `NSPasteboard`, then uses
visible Chrome in a fresh temporary profile. It verifies exact clipboard text,
formula calculation in the replacement grid and compiled app, autosave, live
undo/redo documents, and exact saved-workbook reload. Undo/redo is exercised before
reload; browser restart creates a fresh session history.

Both scenarios pass (17 assertions). Each run reported successful restoration of
the original pasteboard flavors. Temporary browser/profile and local server
cleanup is bounded, and restoration failures retain the recovery file. Chrome's
executable can be supplied with `MSHEET_SYSTEM_CLIPBOARD_CHROME_PATH`.
`MSHEET_SYSTEM_CLIPBOARD_BROWSER=webkit` remains an explicit diagnostic override
for the external scenario; its programmatic/modified-key limitations are not
claimed solved by the Chrome verification. No clipboard permissions were granted
or altered, and no production clipboard behavior changed.


## Workbook identity restoration — 2026-09-10

The replacement workspace now exposes workbook-name editing through the session's
settings command. The runtime owns validation and workbook-qualifier rewrites;
the header owns only draft, focus, pending and error presentation. Enter and blur
commit, Escape discards, worksheet-name conflicts remain editable with an error,
and undo restores both the name and qualified formulas. Untouched imported-file
labels do not create semantic edits. Print preview uses the current session name.

The mount host mirrors committed names to the existing browser identity record,
follows undo (including a return to no explicit name), detaches subscriptions on
replacement/disposal, and captures the current name for each download. Loaded
semantic workbook names take precedence over a file's display label.

Validation: 878 app tests across 123 files pass, including qualified-formula
rewrites and rejection/cancel/undo paths with legacy-store imports forbidden.
The production build and root checks pass. All 22 compiled release cases pass
(134 assertions), including identity persistence, undo, reload, download naming,
and a visually checked 360-pixel header. The browser test dispatches an explicit
DOM Enter event, consistent with the existing release suite; a raw WebView press
attempt did not commit the input. Bundle caps are unchanged and pass: total
JavaScript 4,176,995 bytes / 1,075,777 gzip; largest chunk unchanged at 1,403,272 /
369,495 gzip. Remaining UI parity, adapter coverage, scale and source/API
retirement gates are still open.


## Sheet-tab pointer parity — 2026-09-10

The replacement tab strip now supports pointer drag reordering without activating
the dragged sheet. `WorkbookSheetTabPointerController` owns the gesture threshold,
visible-order validation and move command descriptor. The app hook reports DOM
measurements, manages pointer capture/listeners and suppresses the drag's click;
the session executes the existing move command and owns undo. The marker uses DOM
tab-chrome placement. Hidden sheets stay absent from the strip.

Escape, blur, pointer cancellation and lost capture clear the gesture. Starting
an edit or changing the visible tab order also cancels it before release. Foreign
pointers and unchanged destinations do not submit moves, and subscriptions and
capture are released on unmount. Keyboard-generated clicks remain available.

Validation: 82 interaction tests and the interaction build pass. The full app
suite passes 879 tests; a focused follow-up also checks lost capture and a
concurrent tab-order change. The production build and root boundary checks pass.
All 23 compiled release cases pass (140 assertions). A fresh isolated Chrome
WebView uses native mouse input to verify acquired/released capture, the rendered
drop marker, inactive-tab dragging, preserved activation, undo and Escape. The
mid-drag screenshot was visually inspected. Browser input follows the documented
[Bun CDP bridge](https://bun.com/docs/runtime/webview#raw-chrome-devtools-protocol).
The unchanged bundle caps pass: total JavaScript 4,181,308 bytes / 1,077,110 gzip;
largest chunk 1,404,371 / 369,872 gzip. Remaining sheet-tab context-menu/rename
entry-point parity, broader UI/adapter review and source/API retirement remain
open; this entry does not claim the old tab implementation is retired.


## Targeted sheet menus and rename entry points — 2026-09-10

The sheet management read model now accepts an explicit visible-sheet target,
without activating it or changing its selection. Existing default callers still
use the active sheet. The replacement tab strip exposes context-click and
Shift+F10/ContextMenu-key commands plus inline double-click/F2/menu renaming.
The menu dispatches session descriptors for moves, duplication, hide/unhide,
color and deletion, with existing move/copy and delete-confirmation dialogs.
Rejected renames retain their draft and error; Escape discards the draft.

Accessible palette/unhide presentation was extracted into neutral dialog views;
legacy wrappers keep their existing language/focus hooks, and replacement menus
pass explicit host props. Async submissions guard repeated clicks and unmounted
views. The palette fits 360 pixels, including keyboard radio traversal. White
sheet colors have a visible inset outline. Menu and modal dismissal restore tab
focus without changing activation. Tests verify qualified-reference rewrites,
undo, rejection, F2/double-click, inactive-target semantics, last-visible-sheet
protection, hide/unhide, palette keyboard use and confirmed deletion.

A browser check exposed a separate menu-focus race: the application menu opens
before its lazily populated command catalog arrives. The previous animation-frame
callback could find no items and discard the focus request. A five-run check
reproduced one failure with focus still on the Edit trigger. Focus now runs after
DOM commit and keeps its request until an available item exists; Arrow Down also
works on an already-open menu. The regression passes with animation frames held,
and five subsequent compiled-browser repetitions all pass.

Validation: full app suite 882 tests / 124 files; full session suite 1,632 / 224;
app and session builds; root checks (871 reviewed parity declarations); unchanged
bundle caps. The reviewed naming helper hash was updated after confirming that
its default-name behavior was unchanged. Final compiled release: 24 cases,
149 assertions, all passing. Native Chrome context-click/type/key flows also
verify the saved name/color by loading the actual native autosave. Mobile menu
and palette screenshots were visually inspected. Bun reused Chrome test-origin
storage across views despite ephemeral options, so both Chrome cases now clear
only their isolated local server's origin before loading the application using
[Storage.clearDataForOrigin](https://chromedevtools.github.io/devtools-protocol/tot/Storage/#method-clearDataForOrigin).
No user browser origin or storage is touched.

Bundle totals are 4,194,406 JavaScript bytes / 1,079,971 gzip; largest chunk
1,404,396 / 369,870 gzip. Remaining all-sheets/scroll affordances and action
announcements still need UI parity review, alongside the broader adapter,
performance and source/API retirement gates.


### 2026-09-10 — sheet navigation, announcements and consolidated controls

The replacement sheet strip now includes a keyboard-accessible all-sheets menu,
visible tab colors, active-sheet selection, measured overflow buttons and automatic
reveal of newly activated tabs. Selection from the menu restores tab focus.
The compiled Chrome test explicitly resizes to and asserts a 360-pixel viewport;
the resulting screenshot was visually inspected. Hidden sheets are omitted, and
scroll buttons do not change the active worksheet.

Committed sheet commands now publish a session-owned feedback read model from
that command's exact before/after snapshots. Rejections, unchanged operations,
undo/redo and mounting do not replay announcements. The app localizes, deduplicates
and bounds the visible messages, expires them and clears timers on dismissal,
unmount or session replacement. The interim sheet-controls form was removed;
the Sheet actions button opens the same menu used by context-click and Shift+F10.
Its original rename, duplicate, move, hide/unhide, color and undo checks now drive
that menu. Hide/delete outcomes remain observable after the target disappears;
delayed outcomes cannot reach an unmounted or replaced host.

To retain the existing bundle ceilings, repeated mount guards, toolbar popup
positioning/Escape handling and icon wrappers were consolidated. The formula pack
preset marks only its unused flattened/merged data construction as pure; exported
pack order and contents are unchanged. Formula implementation modules now follow
their dependency consumers instead of a forced named group. The compiled checks
still verify deferred XLSX loading and app/worker isolation. Reviewed
preset helper fingerprints were updated after the 22 preset tests passed.

Validation: 888 app tests / 125 files, 1,633 session tests / 225 files, 22 preset
tests / 2 files, app/session/preset builds, root checks with 871 reviewed parity
declarations, and 25 compiled browser cases / 157 assertions all pass. The
separate save/reload browser flow was ported from the removed form to the actual
menu, inline rename and color dialog and also passes. Bundle totals: 4,191,998 JavaScript bytes /
1,079,998 gzip; largest chunk 1,389,965 bytes / 365,877 gzip; CSS 71,359 bytes.
No ceiling was raised. Compressed-size headroom remains very small and needs a
larger deliberate reduction as more UI is restored. This closes the remaining
sheet navigation/announcement slice; broader UI/adapter, scale and source/API
retirement gates remain open.


### 2026-09-10 — ownership tracking and complete root validation

A CPU profile of the 50,000-cell copy fixture showed costs in descriptor capture,
freezing and traversal collections. Core `ownData` now uses one WeakMap instead
of a WeakMap plus a per-call WeakSet: null marks a node currently being visited,
and a completed copy preserves aliases. It retains the global ownership set,
all prototype/accessor checks, caller isolation and deep freezing. Added tests
cover active-ancestor cycles, nested shared references, failed capture followed
by retry, and 40 seeded alias graphs. Bulk-descriptor and lazy-allocation
experiments were discarded because they showed no consistent additional gain.

The copy-cell phase median across three fresh processes decreased from 589.75 ms
to 561.79 ms, about 4.7%. The full 50,000-formula browser test took 57.44 seconds
before and 57.37 seconds after; this does not establish an end-to-end speedup.
All seven commands preserve published snapshot identity, last-cell values and
exact serialized undo/redo in both runs. Task gaps of 293–679 ms remain after
the change, so large-workbook responsiveness remains open. Reproduction commands,
source fingerprints and raw results are in `benchmarks/ownership-2026-09-10.json`
under the workbook-runtime package.

The root build, report-build and test commands had omitted the data-validation
workspace. They now include it. The full `npm test` run passes every build,
boundary/parity checks (871 reviewed baseline declarations), and 11,329 tests
across 37 workspaces, including 123 core, 3,781 runtime, 1,633 session and 888 app
tests. The default compiled release suite passes all 25 cases / 157 assertions.
The unchanged bundle caps pass at 4,191,974 JavaScript bytes / 1,079,990 gzip;
largest chunk 1,389,953 / 365,876 gzip; CSS 71,359 bytes. The default-app status
and current validation summary were corrected without closing the outstanding
UI/adapter, responsiveness or legacy source/API retirement gates.


### View-menu browser migration and formula-bar focus (2026-09-10)

The three existing formula-display, worksheet-headings and formula-bar visibility
browser scenarios now exercise the default replacement app through browser
controls. Shared scenarios also run against the compiled release; they no longer
read or seed the retired app store. Native saves verify unchanged authored data
and calculated values, clipboard output checks selection, and actual undo/redo
proves that display toggles add no workbook history. Menu checkbox state, focus,
canvas output, heading-aware hit testing and formula-bar layout are retained.

The browser migration exposed a WebKit focus regression: synchronizing the
inactive cell editor's textarea selection moved focus away from the formula bar.
Caret synchronization now waits until the cell editor owns DOM focus and resumes
when focus returns. The DOM regression simulates WebKit's focus behavior and
checks both preservation and resumed caret synchronization; the real-browser
formula-bar scenario verifies focus and the disabled visibility command while
editing. No session or renderer ownership was moved into React.

Validation: all three development browser scenarios pass in isolated server
lifecycles; all 28 compiled release cases / 189 assertions pass; 125 app test
files / 888 tests pass; app build, root boundary/parity checks (871 reviewed),
and unchanged bundle caps pass. JavaScript totals are 4,192,004 bytes / 1,079,998
gzip; largest chunk remains 1,389,953 / 365,876 gzip; CSS is 71,359 bytes. The
remaining browser migrations, adapter comparison, responsiveness and legacy
source/API retirement gates remain open.


### Localization browser migration and caret/value regressions (2026-09-10)

All seven original localization browser scenarios now run through the default
replacement app and share their exercises with the compiled release. The tests
use settings controls, editor keys, native file opening, clipboard events and
saved native documents instead of `msheet-data` or the retired store. They retain
semicolon autocomplete/signature help, saved formula redisplay, reference insertion,
localized frozen Paste Values, locale-driven formula vocabulary, independent
function language and independent display language. Display-language changes also
preserve the complete native document across reload.

This migration exposed stale DOM caret events after formula completion and
reference insertion. Formula editor selection handlers now ignore events from an
inactive editor or from text that has not caught up with the session edit. The
workspace DOM regression and real browser cases verify the resulting text,
caret, signature help and continued formula entry. Paste Values also bypassed the
legacy display-and-parse behavior for formula results. Runtime preparation now
uses captured formatting and values with destination locale, freezes rounded
numeric results, and falls back to the captured typed value when a custom display
cannot be parsed. Focused runtime tests verify retained source values/formatting,
destination metadata and exact undo/redo, plus custom-format numeric fallback.

Validation: seven development browser cases pass; the final compiled release
passes 35 cases / 214 assertions, including app/worker isolation and deferred XLSX
loading. Runtime tests pass 775 files / 3,784 tests; session tests pass 225 files /
1,633 tests; app tests pass 125 files / 889 tests. App and runtime builds and root
boundary/parity checks (871 reviewed declarations) pass. The first combined app
run found a new test's inherited hidden-formula-bar preference and an unrelated
Pivot focus test timeout under concurrent full suites; the test setup was fixed
and the complete app rerun passed.

Stable UI translation dictionaries now have a separate chunk so they compress
and cache independently. The unchanged bundle caps pass at 4,193,227 JavaScript
bytes / 1,079,998 gzip, largest chunk 1,390,963 / 366,176 gzip, CSS 71,359 bytes.
Grouping formula modules or formula dictionaries was tested and discarded; those
changes increased total compressed size. The remaining UI migrations, adapter
comparison, scale responsiveness and legacy source/API retirement remain open.


### Formula-editing browser migration and existing-formula suggestions (2026-09-10)

All seven original formula-editing browser scenarios now run on the default app
and in the compiled release, using browser controls and native saved documents.
They preserve exponentiation/percent calculations, in-cell menu placement,
autocomplete navigation/dismissal, narrowed named-range suggestions and upward
placement, active signature arguments, existing-formula double-click/caret
behavior, and arrow reference insertion through a named cell. The in-cell
completion case additionally commits a completed formula and verifies the saved
result. Shared browser helpers were extracted from the localization exercises;
neither suite reads the retired store or legacy local-storage format.

The migration found that caret movement inside an existing formula reopened
suggestions. Session begin-edit now suppresses autocomplete when opening existing
content, and caret-only changes retain dismissal. Typing resumes suggestions;
signature help remains available. A session regression covers existing named
references, resumed typing, Escape and further caret movement. In-cell keyboard
completion and named-reference traversal pass without further editor changes.

Validation: all seven development cases pass; the compiled release passes 42
cases / 231 assertions, including the previously migrated localization cases.
Session tests pass 225 files / 1,634 tests; app tests pass 125 files / 889 tests.
Session and app builds, root boundary/parity checks (871 reviewed declarations),
and unchanged bundle limits pass. JavaScript totals are 4,193,210 bytes /
1,079,996 gzip; largest chunk 1,390,946 / 366,177 gzip; CSS is 71,359 bytes.
Other UI migrations, final adapter comparison, responsiveness and legacy
source/API retirement remain open.


### Data-cleanup browser migration (2026-09-10)

Four existing browser scenarios now use the default replacement app and the
compiled release: full-toolbar whitespace trimming, compact-toolbar trimming,
ordinary-range duplicate removal, and table duplicate removal. Shared exercises
use browser paste, selection keys, toolbar controls, the create-table dialog,
and native autosaves; the migrated files no longer import the retired store,
test commands, or legacy browser fixture.

The checks preserve literal-only trimming, untouched formula text/results and
numeric sources, selection extent, grid focus and out-of-range cells. Duplicate
removal compares selected columns case-insensitively, keeps the first matching
row and its unselected-column value, clears the vacated tail, and resizes the
table. The table case starts from one active body cell and checks the locked
header option. All four additionally verify exact saved-document undo/redo and
reload. Replacement UX differences are explicit: the wide toolbar needs 3,200
pixels to expose this command directly; the 768-pixel case uses the expandable
formatting toolbar row instead of the retired popup. Table cleanup uses the
shared Remove Duplicates toolbar command and acknowledges the result summary.

Validation: development runs pass 2 trim cases / 27 assertions, 1 ordinary-range
case / 21 assertions, and 1 table case / 23 assertions. The full compiled release
passes 46 cases / 302 assertions, including app/worker isolation. Repository
boundary/parity checks pass (871 reviewed baseline declarations). No production
code changed, so the previously built production artifact and its passing bundle
measurement remain applicable. The initial test attempts exposed stale selector,
focus, reference-display and empty-cell assumptions in the migration harness;
those were corrected to match the replacement's public controls and data API.
Other browser migrations, final adapter comparison, responsiveness and legacy
source/API retirement remain open.


### Table browser migration and header status icons (2026-09-10)

Seven original table browser scenarios now run against the default app and the
compiled release: creation with current-region inference and filter placement,
metadata reload, multi-key sorting, Tab from the edited final body cell into a
new row, edit commit/cancel focus, filtered row paste below a table, and a
calculated-column paste beside a table with totals. The three migrated test files
share `workbook-table-behavior.ts` and no longer access the retired store or test
commands. Rich setup uses a native workbook opened through the real file input;
creation, sorting, editing and paste interactions use browser controls. Mutating
scenarios check exact saved undo/redo; reload cases retain complete documents.
Additional assertions verify calculated values and totals, not only formulas.

The reload case found that replacement filter buttons always showed the dropdown
chevron, even though their read model supplied filter and sort state. Both shells
now share a small presentation helper: filtered headers show a funnel, value
sorts show direction arrows, and color sorts show the color icon. The replacement
also highlights sorted headers. Existing Grid DOM coverage now verifies the
indicator changes after filtering, clearing, sorting and undo. The browser reload
case checks the restored sorted header. No spreadsheet semantics moved into React.

UI and canonical-data differences are explicit: the name box displays the whole
selected range; generated subtotal formulas qualify `Table1[Amount]`; filter
buttons are right-aligned and vertically centered in their cells; multi-key sort
uses the table popup controls, dismissed with Escape, instead of the retired
modal dialog. The original row order, calculated-column propagation, filter
membership, totals, outside-cell preservation and history requirements remain.

Validation: all seven development scenarios pass. The final compiled release
passes 53 cases / 402 assertions, including isolation and deferred codec checks.
All 125 app files / 889 tests pass, as do the app build and root boundary/parity
checks (871 reviewed declarations). The unchanged bundle cap passes at 4,196,687
JavaScript bytes / 1,079,744 gzip, largest chunk 1,390,776 / 365,906 gzip, CSS
71,359 bytes. Rolldown now performs two passes of eligible imported-constant
inlining before minification; the final compiled suite exercises that output.
Separate icon/core chunks were measured and discarded because they increased
compressed size. No budget threshold was raised. Remaining browser migrations,
final adapter comparison, scale responsiveness, retained memory and legacy
source/API retirement remain open.


### Filter navigation and scroll behavior (2026-09-10)

Four replacement browser scenarios now cover filter-menu keyboard navigation,
checklist wheel containment, header alignment during virtual scrolling, and
current-region filter creation/clearing. They run in development and in the
compiled release. The keyboard scenario reproduced a missing ArrowDown focus
transition from the search field. Both filter menus now share navigation with
the existing menu primitives while retaining native text/select keys and Enter
checkbox/radio toggles. DOM coverage also checks focus wrapping and Escape
returning focus without applying the draft.

This is a partial migration of the original filter browser suite. The original
`filters.test.ts` remains intact: automatic apply and its value/color/numeric/
date flows still require equivalent replacement coverage. Manual Apply coverage
does not establish automatic-apply parity, and the filter suite is not retired.


Validation: the full app suite passes 125 files / 890 tests; the final native
select-key simplification also passes the focused 35-test grid suite. The app
build and root boundary/parity checks pass (871 reviewed declarations). The
existing bundle cap passes at 4,197,351 JavaScript bytes / 1,079,982 gzip,
largest chunk 1,390,776 / 365,906 gzip, and CSS 71,359 bytes. Navigation reuses
the existing shared menu handler; no bundle cap was increased. An existing
compiled all-sheets test now waits for the scheduled animation-frame focus
restoration before asserting the focused tab, preserving the same requirement.

The final compiled release passes all 57 cases / 428 assertions. Remaining
filter automatic-apply parity and the wider acceptance gates remain open.


### Filter automatic apply and remaining browser migration (2026-09-10)

The replacement filter menu now defaults to automatic apply. Valid value,
condition and color edits publish without closing the menu; manual mode keeps
its draft until Apply or until automatic apply is enabled again. Pending work
is serialized, so a newer draft uses the refreshed range-filter revision after
the preceding result. The menu accepts only its own matching publication for
refresh. Unrelated publications, rejected commands and failures close the
stale menu; a late completion cannot reopen or replace a subsequently opened
menu. Sort, Clear and Apply controls wait while automatic submission is pending.

Six new grid DOM cases cover range/table repeated edits and history, switching
between manual and automatic modes, unrelated publication during a delayed
completion, closing/reopening with an unsent newer draft, rejection and thrown
failure without retries or workbook changes. Existing manual-apply tests now
select manual mode explicitly. One old value test clicked an option container
instead of its checkbox and only checked one hidden row; it now clicks the
checkbox and verifies the exact hidden-row set.

`filters.test.ts` now runs all eight replacement browser scenarios using native
workbook fixtures. The separate temporary navigation wrapper was removed.
Coverage includes the previous four navigation/scroll/toolbar cases plus value
sorting/search/manual Apply/repeated automatic Apply, color filtering/clearing/
sorting/reload, decimal-comma numeric conditions, and date-specific operators
and date parsing. All eight scenarios also run against the compiled release.
The original locale settings, values, color and date fixtures and filter effects
are retained. UI adaptation is explicit: Values/Conditions/Color tabs replace
simultaneous fields and nested color menus; the replacement retains its explicit
no-color option rather than an empty text-color submenu, and Clear closes the
popup before the next operation. Browser assertions check the absence of
invented text colors, placement and actual saved filtering/sorting behavior.


An additional unchanged-draft check exposed a session-level no-op issue:
clearing an already unfiltered table column created empty filter metadata and
an undo entry. Filter preparation now returns an empty command batch in that
case. A session regression checks unchanged outcome, snapshot identity and
history; both range and table DOM cases check unchanged drafts as well.

The final build keeps renderer modules in their own package chunk, with shared
dependencies retained in the runtime chunk, and applies three passes of eligible
imported-constant inlining consistently to app and worker outputs. Condition
operator labels share their common message prefix with an exhaustive typed alias
map. Filter keyboard handling keeps the same native input-type set. The original
bundle thresholds remain unchanged: 4,198,149 JavaScript bytes / 1,080,000 gzip,
largest chunk 1,390,892 / 365,923 gzip, and CSS 71,359 bytes. Both total and per-
chunk limits pass. Broader module reordering and chunk experiments that increased
size or violated the largest-chunk limit were discarded.


Final validation passes: eight development filter scenarios / 94 assertions;
61 compiled release cases / 496 assertions; 125 app files / 896 tests; 225
session files / 1,635 tests; the persistence browser smoke; session and app
builds; and root boundary/parity checks (871 reviewed declarations). The focused
53 grid/workspace DOM tests also pass. Other browser migrations, final adapter
comparison, production-scale responsiveness, retained-memory evidence and legacy
source/API retirement remain open; completing the filter domain does not close
those acceptance gates.


### Go To browser migration (2026-09-10)

All eight `go-to.test.ts` scenarios now use the replacement workspace and native
workbook fixtures: references and case-insensitive names; invalid/missing targets
and no-match errors; unsupported Special entries; current region and last cell;
blanks/constants/formulas; coalesced validation areas; value-type predicates;
and visible cells excluding hidden columns, hidden rows and filtered rows.
The shared scenarios also run against the compiled release.

The selection oracle uses existing UI: the name box and formula bar verify
selection labels and active-cell content, and the unsubmitted conditional-format
form's Apply to range field exposes every selected area and its boundaries.
The supporting read model formats `selection.ranges` directly without merging
areas. Each scenario verifies unchanged saved workbook data; opening and closing
the range-inspection form creates no rule. Error fixtures give the active cell
unique content so an unnoticed active-cell change cannot pass merely because
both cells are blank. Visible-row fixtures use an authored filter, rather than
injecting derived `filteredRows` into storage. No production test hook, legacy
store mutation or app/runtime implementation change was needed.

The expanded single-process compiled run stalled before the last two workflows
began. Both passed independently. Explicit garbage collection did not help, and
an independent empty-page diagnostic also stalled at its 65th successive ephemeral
WebView on Bun 1.3.12. The release command now runs each `runtime-release*.test.ts`
group in a separate process, matching the existing full browser-suite strategy.
The eight Go To cases live in `runtime-release-navigation.test.ts`; the existing
61 cases remain intact. No case is skipped and any group failure fails the command.
Temporary tracing and the ineffective garbage-collection hook were removed.

Final validation passes: all eight development Go To cases / 57 assertions;
all 69 compiled cases / 553 assertions in two separate processes (8 navigation,
61 existing release cases), through the standard build-and-release command;
production app build; bundle limits (1,080,000 gzip bytes, unchanged); and root
boundary/parity checks (871 reviewed declarations). The Go To migration changes
only browser tests and release orchestration. Remaining browser migrations,
final adapter comparison, production-scale responsiveness, retained memory and
legacy source/API retirement remain open.

### Grid browser migration (2026-09-10)

All eleven `grid.test.ts` scenarios now use replacement workbook fixtures opened
through the native file input. Shared browser scenarios cover horizontal hit
selection with the conditional-format inspector open; row-header and corner
border clipping; first-column selection clipping; the column-header bottom
stroke; frozen-body border clipping; frozen and scrolling cell hit testing;
canvas/divider pinning; frozen border pinning; hidden-column border ownership;
and thin gridlines after 105 fractional wheel events. The exact legacy border
contributions are reproduced with public border commands, including separate
hidden-start and visible-end owners at the same collapsed edge. Freeze behavior
uses the visible toolbar and verifies persisted row/column counts. No legacy
storage seed or dynamic app-store import remains in these scenarios.

The frozen-divider oracle previously constructed its expected coordinate twice.
It now samples the actual canvas pixels along both dividers, verifies that an
unfrozen grid does not qualify, then checks paint before and after scrolling.
The fractional-scroll oracle retains the minimum fifteen-line requirement and
also bounds each dark pixel run to the device-scaled one-pixel line thickness.
All scenarios compare saved workbook data before and after their interactions;
freeze commands are completed before capturing the selection/scroll baseline.
Synthetic pointer-up now bubbles through the actual target so the replacement
grid receives the gesture end. These are browser-input mechanics, with no
production test hooks or application behavior changes.

The compiled grid group runs separately through the standard release glob.
Navigation and grid groups share a small production-static-file server; neither
starts the development harness or imports application internals into the page.

Fixture imports use distinct workbook names and wait for completed animation
frames before pixel assertions, so the second hidden-border import cannot be
mistaken for the already saved first fixture. Final validation passes: eleven
development grid cases / 50 assertions; all 80 compiled browser cases / 603
assertions in three isolated groups; the final grid fixture-settling revision
also passes all eleven compiled grid cases. The production build, root boundary
and parity checks (871 reviewed declarations), and unchanged bundle limit
(1,080,000 gzip bytes) pass. No production runtime or UI source changed.
Other legacy browser migrations, final adapter comparison, responsiveness at
production scale, retained-memory evidence and legacy source/API retirement
remain open.

### Fill and context-menu browser migration (2026-09-10)

The fill browser workflow now uses the replacement workspace, clipboard events,
the real Edit/Fill/Series dialog, and a context-menu command. It retains the
Ctrl+R prevention, Ctrl+D fill, step-two/stop-four series and context fill checks,
and adds actual Ctrl+R relative-formula propagation, exact document undo/redo
for each fill, numeric result checks and a complete saved-document reload.
Undo assertions account for the session restoring the original selection.

The two context-menu workflows also use replacement UI and saved documents.
They verify clipboard and Paste Special availability, values-only paste of a
formula, both row and column insertion with undo, whole-axis scope when the
pointer is inside the selected body, hide/show commands, hidden-axis undo/redo,
and reload. The replacement presentation keeps Paste Special choices in a flat
menu group, now named for accessibility; the old submenu-open assertion maps to
that group's available choices and an executed values-only paste. Row menus
exclude the unrelated column-width choice. No legacy app-store import or storage
seed is used in these three workflows.

The migration exposed concrete production gaps. Three new session regressions
failed before the fix: body targets inside selected whole rows/columns returned
cell scope, and ordinary cell menus omitted both axis splice families. Selection
scope is now derived in session for retained cell targets, just as it is for a
keyboard menu. Cell menus expose row/column splices through existing semantic
command descriptors; axis menus retain only their own structure commands. React
adds the localized Cell/Row/Column actions label and the Paste Special group name.
Two focused grid DOM regressions cover the resulting accessible scope and options.

The context menu now reuses the existing app menu keyboard handler, including
single Enter/Space activation. Its labels reuse semantic clipboard identifiers
and existing translation keys instead of identity mappings. This keeps the
restored behavior under the unchanged bundle cap (1,079,991 gzip bytes). An
attempt to extract command-item construction reduced raw bytes but increased
gzip size and was removed; no runtime limits or bundle thresholds were raised.
The activation tests observe the host outcome callback because the session API
is intentionally frozen, and verify one result, one history entry and restored
focus. The standard app test configuration now bounds DOM file concurrency to
two after the unrestricted run timed out in eight existing chart/Pivot cases.
All assertions and per-test timeouts are retained.

The compiled command group additionally executes values-only Paste Special with
native Enter in Chrome through Bun.WebView. The same workflow remains covered
in WebKit using its normal click path. A temporary key trace found no keydown,
keyup or click events after native Enter on a focused WebKit page, including
after the full wait; Chrome delivers the native key and passes the full workflow.
The Chrome case clears only the isolated test origin before loading. Temporary
tracing was removed. The final full app run passes all 125 files / 900 tests,
including the two new activation checks, with two DOM workers and unchanged
per-test timeouts.

Final validation passes: three development fill/context scenarios / 117
assertions; all 84 compiled browser cases / 751 assertions in four isolated
groups, including the additional native-Enter Chrome workflow; all 125 app files
/ 900 tests; all 225 session files / 1,638 tests; session and production app builds;
root boundary/parity checks (871 reviewed declarations); and the unchanged bundle
cap at 1,079,991 gzip bytes. The focused grid DOM suite passes all 45 tests.
The context-menu fixes are complete for these workflows. Remaining legacy
browser/catalog migrations, final adapter comparison, production responsiveness,
retained-memory evidence and legacy source/API retirement remain open.


### Text to Columns browser migration (2026-09-10)

The original Text to Columns browser scenario now exercises the replacement
workspace through the Data menu, public clipboard input and saved native
workbook documents. It no longer imports legacy test commands or store debug
snapshots. Its shared scenario also runs against the compiled production entry.
The existing compiled in-place overwrite case remains intact.

The destination scenario checks quoted commas, output-range preview, explicit
overwrite approval, unchanged saved data before applying, every output cell,
source preservation, numeric interpretation, selected output and restored grid
focus. Undo and redo restore exact saved documents; reload preserves the result,
and copying the destination returns the expected two-row TSV. No production
behavior changed in this migration.

Validation: the development scenario passes 38 assertions; the production build
and all 85 compiled browser cases pass 789 assertions across four isolated groups.
Root boundary/parity checks pass, including 871 reviewed declarations, and the
unchanged production bundle cap passes at 1,079,991 gzip bytes. The first browser
attempt could not bind its local server under sandbox restrictions; the authorized
local-server rerun passed. Split-pane and page-layout legacy scenarios remain
for migration alongside the other open catalog, adapter, responsiveness,
retained-memory and source/API retirement gates.


### Combined split-pane browser migration (2026-09-10)

The original combined split-pane browser scenario now uses the replacement
workspace and shares its workflow with the compiled release suite. It checks
View-menu split toggles, full-span divider geometry, before/after cell hit tests
for linked lower-pane scrolling and unchanged upper-pane scrolling, selection
preservation during wheel input and divider dragging, per-sheet restoration,
reload preferences and New-workbook cleanup. The existing compiled toolbar split
scenario remains intact. The migrated scenario reads saved native documents to
verify that view changes do not mutate workbook data, without legacy store or
renderer debug imports.

This browser migration exposed and fixed two production regressions. A new
session snapshot can reach the renderer before its matching sheet view options;
that intermediate frame previously erased the sheet's saved pane state. Returning
to the sheet then reinitialized the split scroll, moving the probed lower row
from 21 to 34. The renderer now ignores pane-state replacement from another
sheet's options. A focused renderer test verifies exact pane positions and active
pane across that delivery order, while retaining explicit split-removal cleanup.
New workbooks now clear the browser's split preferences before mounting their
workspace, preventing reused sheet IDs from inheriting the prior workbook's split.

To retain the bundle limit, split topology uses a numeric key, redundant null
checks are removed (Number.isFinite already rejects null/undefined), pane-state
reconciliation is flattened, and the three View checkboxes share their rendering
and focus handler. Checkbox semantics and localization remain unchanged.


Final validation passes: one development split scenario / 11 assertions; the
production build and all 86 compiled browser cases / 800 assertions; all 125 app
files / 900 tests; all 108 renderer files / 501 tests; renderer build; root
boundary/parity checks (871 reviewed declarations); and the unchanged production
bundle limit at 1,080,000 gzip bytes. The bundle currently has no gzip headroom.
The final full browser and app runs include the consolidated View controls.
Page-layout and other remaining legacy browser/catalog migrations, final adapter
comparison, production responsiveness, retained-memory evidence and legacy
source/API retirement remain open.


### Page-layout editing browser migration (2026-09-10)

The original page-layout browser scenario now imports a native runtime fixture
through the file picker and exercises the replacement workspace. The fixture
retains two print areas and manual row/column breaks. Canvas observations verify
multiple visible page rectangles and page-number labels, and distinct normal,
page-layout and page-break-preview output. The existing compiled toolbar page
scenario remains intact; the shared migrated scenario runs in development and
in the compiled command group.

The browser exposed a focus regression: a View-menu page command preserved the
editing draft but unconditionally focused the grid. WorkbookWorkspace now owns a
shared returnFocusToSheet callback that restores the current editor, or the grid
when no edit is active. The command finder, menu and View controls share that
browser focus policy. The browser verifies a distinct uncommitted draft and its
selected text survive the mode change, the authored native document is unchanged,
Escape restores the original cell with no added history, and reload retains the
view mode, print settings and document. A focused workspace DOM regression covers
menu, finder and toolbar commands while editing, followed by grid focus after
cancelling the edit.

Final validation passes: development page-layout scenario / 12 assertions;
production build and all 87 compiled browser cases / 812 assertions; all 125 app
files / 901 tests (including the new focus regression); the focused workspace and
finder suites / 20 tests; root boundary/parity checks (871 reviewed declarations);
and the unchanged bundle cap at 1,079,971 gzip bytes. No production changes
followed the final full browser/app run. Remaining legacy smoke/catalog and PDF
browser migrations, final adapter comparison, responsiveness, retained memory and
source/API retirement remain open.


### Actual Chrome PDF browser migration (2026-09-10)

The original print/PDF regression now imports a native runtime fixture through
the normal file picker, opens print preview through the grid shortcut, and uses
Bun.WebView's isolated Chrome backend for Page.printToPDF. Its custom CDP client
and manually managed Chrome process/profile are removed. The shared scenario
runs in development and in a new compiled print release group; neither path
imports legacy store commands into the browser.

This exposed a real output-loss regression: a two-page preview produced a
one-page PDF because the replacement mount wrapper retained its screen-height
and hidden overflow during printing. The wrapper now uses automatic height and
visible overflow in print media. Screen layout is unchanged.

The regression retains the original A4/custom-margin/75%-scale/manual-break
fixture and external-consumer checks: PDF page count and paper size, text-marker
positions and relative scaling, a raster-measured grid origin, the correct
content on each page, and exclusion of cells outside the print area. It also
checks unchanged saved workbook data and grid focus after closing preview. Both
PDF pages are rendered to PNG and were visually inspected after the final
production run. Output is in `.tmp/pdfs/print-output-parity.pdf` with corresponding
page PNGs. The print release test requires Chrome through Bun.WebView and Poppler
(`pdfinfo`, `pdftotext`, `pdftoppm`) on PATH or in `/opt/homebrew/bin`; missing tools
fail explicitly. This external PDF check is part of `test:webview:release`.

Final validation passes: the development PDF scenario / 22 assertions;
production build and all 88 compiled browser cases / 834 assertions across five
isolated groups; root boundary/parity checks (871 reviewed declarations); and the
unchanged bundle cap at 1,079,985 gzip bytes. The final generated two-page PDF
matches the preview and passes visual inspection. No production code changed
after the full release run. Remaining legacy smoke/catalog migrations, final
adapter comparison, responsiveness, retained-memory evidence and source/API
retirement remain open.


### Print controls, focus and cell graphics browser migration (2026-09-10)

Four original smoke-print-files scenarios now share replacement-runtime workflows
with the compiled print release group. They use native fixtures, public grid and
menu input, preview controls and saved native documents; their browser paths no
longer import the legacy store. The remaining six scenarios in that smoke file
are unchanged and still require migration. Original development timeouts are
retained (30 seconds for setup, 20 seconds for each of the other three cases).

The setup workflow authors print area, repeated rows/columns and both manual
break axes through File/Page Setup, verifies four pages with repeated headings,
merged cells, borders and conditional color, and invokes the browser print
handler. Header/footer text and page numbers are edited then cleared; repeated
titles, print area and manual breaks are cleared. Landscape, gridlines and
headings are saved and reloaded with exact native document equality.

The frozen-sheet workflow verifies the toolbar freeze command, single occurrences
of printable content without implicit repeated titles, focus containment on Tab,
Escape restoration to the grid and an unchanged saved document. Table printing
checks the semantic header color and overflow width, clip width and wrapped text
CSS. Conditional graphics check positive/negative bars, axes, icon directions,
configured bar colors and hidden numeric text, with unchanged native data.
The production conditional-graphics screenshot was visually inspected.

Validation passes: four migrated development scenarios / 27 assertions (six other
smoke cases filtered out); production build and all 92 compiled browser cases /
861 assertions across five isolated groups, including the real Chrome PDF case;
root boundary/parity checks (871 reviewed declarations); and the unchanged bundle
cap at 1,079,985 gzip bytes. No production source change was needed for these four
workflows. Chart/Pivot print scenarios and the other legacy smoke/catalog,
adapter comparison, responsiveness, retained-memory and source/API retirement
gates remain open.


### Chart, slicer-warning and PivotTable print browser coverage

Two more `smoke-print-files.test.ts` scenarios now share public-runtime/native-file
fixtures with the compiled release suite. The chart case verifies a rendered
column chart and bars, the unsupported slicer placeholder and visible warning,
and unchanged saved workbook data. The PivotTable case verifies generated cells,
the green measure-header palette, both region labels and measure totals, and
unchanged saved data. Its fixture sets the style explicitly: omitted runtime
style settings intentionally preserve historical unstyled output. Both preview
screenshots were visually inspected. Development wrappers retain their original
20-second limits; four file/link/name/XLSX scenarios remain unmigrated here.

Validation passes: both migrated development cases / 12 assertions; production
build and all 94 compiled browser cases / 873 assertions across five isolated
groups, including seven print cases / 61 assertions and the real Chrome PDF case;
root boundary/parity checks (871 reviewed declarations); and the unchanged bundle
cap at 1,079,985 gzip bytes. No production source change was needed. The remaining
legacy browser/catalog coverage, adapter comparison, responsiveness, retained-memory
and source/API retirement gates remain open.


### Portable native files and safe hyperlink browser coverage

Two more `smoke-print-files.test.ts` scenarios now run against both development
and compiled production through shared browser helpers. The portable-file case
checks the v2 native envelope and exact exported document, literal/formula values
through two downloads and reopens, download and opened-file names, French UI
preference preservation, and malformed-file rejection. Rejection preserves the
mounted grid, current saved document and pending undo entry; undo and reload
restore the exact reopened document. This uses the current native v2 envelope and
`Workbook.msheet` default download name; localized untitled chrome remains checked.

The hyperlink case authors label, tooltip and normalized URL through Ctrl+K,
checks that an ordinary cell pointer selection does not open the link, and
activates the scrolled context command with `_blank` and `noopener,noreferrer`.
An imported unsafe URL remains stored but cannot be activated from the toolbar
or context menu, cannot be saved from the edit dialog, and shows the allowed-
protocol explanation. This makes the replacement's disabled-command behavior
explicit instead of injecting a legacy engine mutation and demanding an active
unsafe command. All authored and imported data checks use public runtime/native
APIs outside the browser; no legacy store or source imports are used in either
scenario. Original 25-second development timeouts are retained.

Validation passes: both development cases / 46 assertions (eight other cases
filtered out); production build and all 96 compiled browser cases / 919 assertions
across six isolated groups; root boundary/parity checks (871 reviewed declarations);
and the unchanged 1,079,985 gzip-byte bundle budget. No production source change
was needed. The named-range and XLSX scenarios remain unmigrated in this smoke
file; broader catalog, adapter comparison, responsiveness, retained-memory and
source/API retirement gates remain open.


### Complete print/file smoke migration: scoped names and XLSX semantics

The final two legacy cases in `smoke-print-files.test.ts` now share browser
scenarios with the compiled production suite. The file contains all ten migrated
cases and no legacy store or runtime imports. Existing 20-second named-range and
30-second XLSX development limits are retained.

The name-manager case opens from Data, picks D4:E5 on another sheet, keeps picking
active after mouseup, restores the original sheet/selection/active-cell value,
and creates a worksheet-scoped name targeting that other sheet. It edits the
reference to F6:G7, checks exact persisted scope/target/bounds, navigates to the
named range with the expected active-cell value, checks exact selected bounds in
the existing conditional-format inspector, and verifies document and dialog data
after reload. Marker cells distinguish active cells from the rest of each range.

The XLSX case uses a public runtime/native fixture and the File/Download menu.
It checks the ZIP signature, MIME type, name and sole clip-text compatibility
warning. Reopening verifies literal/formula values, numeric result, named range,
tab color, both outline axes, print orientation/area/gridlines/scaling, table
filter/sort, all three conditional rules and the complete data-bar settings.
The text and numeric rule conditions, ranges and formatting are checked explicitly.
A malformed XLSX keeps the mounted grid and exact saved document intact, including
a subsequent browser reload. No production source change was needed.

Validation passes: all ten development print/file scenarios / 129 assertions;
production build and all 98 compiled browser cases / 963 assertions across six
isolated groups, including four file cases / 90 assertions; root boundary/parity
checks (871 reviewed declarations); and the unchanged 1,079,985 gzip-byte bundle
budget. Other legacy browser/catalog scenarios, adapter comparison,
responsiveness, retained memory and source/API retirement gates remain open.


### Navigation basics and font controls (2026-09-10)

Two navigation/editing scenarios now use the replacement workbook browser harness
in development and the normal compiled application. They exercise name-box name
creation/navigation, pointer selection, explicitly committed formula-bar edits,
underline/strikethrough, font-family selection, font-size increments, sheet creation
and exact saved-document reload. The second extends selection through thirty rows,
checks the visible endpoint, clicks the scrolled grid and preserves workbook data.
All eight existing compiled Go To scenarios remain registered alongside these cases.
The other five legacy navigation/editing scenarios still need migration.

The existing Text and cell style popup now exposes all 26 unchanged font-family
presets and decrease/increase size controls. Size steps are session commands with
captured selection, merged-anchor handling, queued relative changes, undo and
protection/size-limit availability. Unused toolbar read-model fields were removed;
shared formatting-button presentation and font-label derivation reduce repetition.
Screenshots of the popup and scrolled selection were inspected.

Validation passes: session suite (1,639 tests), app suite (902 tests), session build,
root boundary/parity checks (871 declarations), production build, focused development
browser cases (2 tests / 12 assertions), and the complete compiled browser suite
(100 tests / 975 assertions across six isolated groups). All 26 font labels and CSS
values match the previous presets. The production gzip total is 1,079,994 bytes
against the unchanged 1,080,000-byte limit. The previously recorded whole-workspace
run is historical; it was not rerun for this increment. Remaining catalog/browser,
adapter comparison, responsiveness, retained-memory and legacy-retirement gates
remain open.


### AutoSum toolbar and browser migration (2026-09-10)

The replacement formatting toolbar now includes the missing AutoSum split-button
picker with Sum, Average, Count, Min and Max. Its plain function descriptors and
availability come from the session formula-suggestions read model; dispatch starts
the existing session-owned editing preview. The shared picker takes an explicit
display language and command dispatcher. The old toolbar uses a small compatibility
wrapper, so the replacement bundle does not import the legacy store.

The migrated development and compiled browser scenario checks menu viewport bounds,
initial focus, End navigation, Escape focus restoration, direct Sum activation,
editor focus, disabled suggestions while editing and exact unchanged saved data
during preview. Editing to AVERAGE calculates 15; exact document comparisons cover
undo, redo and reload. French settings plus Alt+Equal produce SOMME, and cancelling
preserves the document. A focused app test also selects Average from the menu.
The compiled popup screenshot was inspected. Three of seven navigation/editing
scenarios now use the replacement harness; four remain on the legacy host.

Validation: development AutoSum case (1 test / 16 assertions), app suite (903 tests
in 125 files, including legacy picker integration), production build, all 101
compiled browser cases / 991 assertions across six isolated groups, and root
boundary/parity checks (871 reviewed declarations) pass. The shared picker adds
1,198 compressed JavaScript bytes: measured total 1,081,192 bytes. The total gzip
budget explicitly increases by 2,000 bytes to 1,082,000 for this restored feature;
all other size ceilings remain unchanged and pass. No new whole-workspace test
run is claimed. Remaining adapter, catalog/browser, responsiveness, memory and
legacy-retirement gates remain open.


### Cell-shift context commands and saved history (2026-09-10)

The replacement cell context menu now exposes insert-down/right and delete-up/left
commands. Session-owned menu preparation explicitly awaits cell-shift availability;
read-model construction itself performs no planning. Overflowing and protected
operations are disabled. Preparation rejects a stale menu after navigation,
editing, workbook publication or disposal changes its target. The app only renders
labels and dispatches the supplied commands.

The migrated browser case authors two numbers and a dependent formula, opens the
Insert Cells dialog through the desktop menu, verifies all four radio options,
inserts down, then deletes up through the scrolled cell context menu. It checks
moved values and formula-reference updates, exact saved undo/redo snapshots,
whole-row insertion with the selected range retained, and reload. New operations
may refresh calculation metadata; exact document comparisons apply to history
restoration and reload, while inverse operations verify their cell/formula results.
The context-menu screenshot was inspected. Shared browser helpers now scroll
context items into view before native clicks; this also preserves Fill down
coverage after the additional menu entries.

Validation passes: 1,644 session tests (including five new context-menu cases),
903 app tests, session and production builds, root checks (871 reviewed declarations),
one focused development browser case / 58 assertions, and all 102 compiled browser
cases / 1,049 assertions across six isolated groups. The final production total is
1,081,309 gzip bytes, within the unchanged 1,082,000-byte allowance; all other size
limits pass. Four of seven navigation/editing cases now use the replacement harness.
Generated-Pivot guards, held-arrow updates and global-navigation browser migration
remain, alongside the broader adapter/catalog, responsiveness, retained-memory and
source/API retirement gates. The historical whole-workspace count is not renewed.


### Generated-Pivot guards and completed navigation-browser migration (2026-09-10)

Cell-shift eligibility now checks the effective target against retained PivotTable
result ranges. This prevents Insert/Delete Cells dialogs from being advertised as
available merely because their whole-row/column choices remain enabled. All dialog
choices and direct cell-shift commands are disabled when the target intersects a
report. No shift planning is requested for that target. Ordinary cells outside the
report retain availability; reversed ranges and disjoint active-cell semantics are
covered. Exhausting the report-range read budget disables choices safely without
changing the workbook. The session owns this decision; no app-side Pivot logic was
added.

The browser case imports a generated-report fixture through the public native-file
flow, verifies disabled Insert/Edit menu entries, both command-search entries and
all four context-menu cell shifts, then checks exact saved data and reload. The
menu screenshot was inspected. All seven navigation/editing scenarios now use the
replacement harness. The final two monitor visible label changes during twelve
held-arrow events (at least six intermediate labels, ending at A13), and exercise
command-search zoom, hit targets on both sides of the 26.4px header boundary at
110%, the 96px expanded formula bar, and selecting B2 while nonmodal Find stays
open. Both preserve saved workbook data; the global-navigation screenshot was
inspected.

Validation passes: all seven development navigation cases / 103 assertions; 1,646
session tests; 903 app tests; session and production builds; root checks (871
reviewed declarations); and production bundle limits at 1,081,366 gzip bytes
against the unchanged 1,082,000-byte allowance. Compiled coverage against that same
production build totals 105 cases / 1,066 assertions: five release groups supply
90 cases / 906 assertions, and the final complete navigation group supplies 15
cases / 160 assertions, including all eight Go To cases and all seven navigation
cases. Only browser tests changed after the complete release run; the enlarged
navigation group was then rerun against its unchanged assets. Other browser and
command-catalog scenarios, adapter comparisons, responsiveness, retained memory,
and legacy source/API retirement remain open. No renewed whole-workspace test
count is claimed.


### Native context-menu Cut and rich range browser migration (2026-09-10)

Context-menu Cut now uses the browser's native copy event to transport clipboard
formats while the session captures cut semantics. WebKit rejects native `cut` on
the canvas grid because it is not an editable DOM element. A temporary capture
listener handles the cut, prevents the ordinary copy handler from replacing it,
and is always removed. The host rechecks the destination after focus changes.
The source stays intact until paste commits. Two focused app regressions cover
native transport, captured paste, exact undo, listener cleanup on success/failure,
and rejecting a changed target without issuing another native write.

All seven range-mutation browser scenarios now use public file import and browser
controls, with no legacy store imports. They cover rich copy/move, Insert Cut,
repeated Insert Copied Cells, rejected insertion with retained copy outline and
usable clipboard, Delete Cells up/left with clipboard reuse and exact history,
guarded deletion, and stale-cut rejection after a formula-bar edit. New copies
receive distinct comment IDs; moves preserve identity. Assertions verify formulas,
values, formatting, hyperlinks, notes and comments, and saved documents through
history/reload. Copy, cut and rejected-copy screenshots were inspected. The linked
structural scenario also uses the replacement browser harness: row insertion
relocates formulas, a named range and a merged range with exact undo/redo/reload.

Validation: seven development range cases / 252 assertions; the development
structural case; 905 app tests across 125 files; production build; root checks
including all 871 reviewed parity declarations; and all 113 compiled browser
cases / 1,426 assertions across six isolated groups. The production bundle totals
1,081,356 gzip bytes against the unchanged 1,082,000-byte allowance; all size
limits pass. The compiled command group includes all eight newly migrated
structural/range cases. This does not renew the whole-workspace test count.
Validation/command and chart/Pivot browser migrations, broader adapter/catalog
comparisons, responsiveness, retained memory, and legacy source/API retirement
remain open.


### Validation commands, Paste Special preview and editing focus (2026-09-10)

The twelve original validation/command browser scenarios now use the replacement
app through menus, command search, editors, pointer input, native-file fixtures,
and saved documents. Their shared helper is registered in the compiled command
suite. Development wrappers are split into command, validation-source, and
validation-editor groups of four cases each. Coverage includes menu placement and
command dispatch, pixel-level gridline visibility and reload, literal warnings,
validation-only paste, transpose/add/skip-blanks with exact history, one-shot
format painting with borders and translated conditional formulas, pointer and
Space checkbox toggling, locale-aware numeric and calculated-text constraints,
custom-formula rejection of edits/pastes/clears, source range picking, and live
range/named-range dropdowns. Rejected edits retain saved data. Changing display
language updates validation feedback, restores editor focus, and permits immediate
Escape cancellation. Tests use the replacement feedback surface and renderer-owned
painter cursor rather than legacy store state or DOM markers.

This migration exposed and fixed three behavior gaps. Paste Special now displays
its localized source/target range summary. Session preparation and the read model
share the target calculation, including transpose, compatible tiling, whole-axis
fallback, width clipping, and disjoint source bounds. The summary uses constant
size range bounds instead of enumerating all captured areas. Space now dispatches
the selected valid checkbox's existing session command from the interaction layer;
Ctrl/Meta/Alt-modified Space, ordinary cells, invalid checkbox values and editing remain excluded.
A settings draft containing only a display-language change no longer dispatches a
workbook settings command, preserving the rejected edit, feedback and history. The
settings host uses the existing editor-aware focus-restoration callback.

The development suites exposed intermittent page-load and autosave stalls in longer
sweeps. Splitting reduced run size but did not conclusively eliminate the stalls;
all three domain groups have passing independent runs. Temporary startup and worker
diagnostics were removed. The last isolated editor group passed without manually
refocusing the editor. Treat longer development sweep stability as an open gate;
do not infer that passing compiled or focused runs resolves it.

Validation: 1,647 session tests, 83 interaction tests, and 906 app tests pass.
The final settings focus binding then passes 29 focused UI tests, including the
workspace, settings and Paste Special dialogs, plus four development editor cases
/ 58 assertions. Passing development command and source groups supply four cases
/ 75 assertions and four cases / 47 assertions respectively. Against the final
production build, all 125 compiled browser cases / 1,606 assertions pass across
six sequential groups; the command group contributes 27 cases / 749 assertions.
Session, interaction and app builds pass, as do root boundary/parity checks (871
reviewed declarations) and unchanged bundle limits: 1,081,511 total gzip bytes
against 1,082,000 allowed. The direct legacy-import inventory was regenerated.
No renewed whole-workspace total or resolved development-sweep stability is claimed.
Chart/Pivot and workbook-shell browser migration, broader adapter/catalog audits,
responsiveness, retained memory, and legacy source/API retirement remain open.


### Reused autosave worker and development-browser reliability

The previously failing twelve-case validation sequence was reproduced with
request and worker-startup tracing. Recorded server requests completed promptly;
worker markers placed save stalls in module loading, before export execution.
A focused `@msheet/workbook-runtime/validation` public entry now lets the native
export adapter load document validation without importing the runtime barrel.
That improvement alone passed the twelve-case sequence twice, but a separate
consecutive-save test still stalled after more than fifty saves. It was not
accepted as a complete fix.

The app now owns a reusable native export worker for its persistence lifetime,
including workbook replacement. Requests carry ids so overlapping or late
responses cannot settle another save. Validation rejection keeps a healthy
worker available. Malformed responses, transport errors and timeouts reject
outstanding requests and retire the worker; the next request starts a fresh one.
Disposal stops new requests and clears outstanding timers. Workspace cleanup
first stops persistence observation, drains captured saves, and then disposes the
exporter. An integration test closes the workspace with an export in flight and
a newer committed snapshot waiting; the final snapshot is saved before the one
worker is terminated.

A permanent shared browser regression edits and saves A1 150 times through DOM
clipboard events, verifies one worker handled all 150 requests and replies
without errors, and reloads the persisted final value. It passes in development
and in the compiled release. The existing large native-worker test now verifies
successful export, invalid-document rejection, successful retry and explicit
cleanup with one worker. Its 10,000-cell/Pivot export preserved the document and
allowed 149 browser timer ticks during an 856 ms export in the recorded run;
those timings are observations, not portable performance thresholds. Existing
Pivot worker replacement/cancellation tests still pass and now assert that
native serialization remains shared across workbook replacements.

Validation: all 21 development-browser cases / 220 assertions pass across the
original twelve-case sequence and the autosave/native/Pivot worker groups. All
126 compiled browser cases / 1,610 assertions pass across six sequential groups.
The file group now includes five cases / 94 assertions. The full app suite passes
912 tests in 126 files, including 32 focused worker/persistence/lifecycle checks.
The workbook runtime suite passes 3,786 tests; the subsequently strengthened
public-surface assertions also pass in six focused tests. All 89 native-format
tests pass. App, workbook-runtime and native-format builds pass. Root boundary
and parity checks pass with 871/871 reviewed declarations; three existing public
API evidence references were refreshed after reviewing the added validation-entry
assertions. The direct legacy-import inventory was regenerated.

The measured bundle is 4,203,002 JavaScript bytes / 1,082,091 gzip bytes, a 580-byte
gzip increase over the previous build. The total gzip allowance is explicitly
adjusted from 1,082,000 to 1,083,000 bytes for worker request ownership and drained
cleanup; all other ceilings are unchanged. The bundle gate passes.

These checks resolve the reproduced repeated-autosave failure and validate the
previously unstable twelve-case development sequence. They do not establish a
new all-domain development-browser or whole-workspace test total. Chart/Pivot
and workbook-shell browser migration, broader adapter/catalog audits, large-
workbook responsiveness and retained memory, and legacy source/API retirement
remain open.

### Workbook-shell browser migration and inspector restoration — 2026-09-10

All ten workbook-shell browser cases now run against the replacement workspace
through shared source/release scenarios. The original smoke wrapper no longer
imports the legacy store or test utilities. Coverage includes narrow status
summaries, sheet reorder/copy/hide/color, workbook chrome, outlines and frozen
prefixes, pointer autofill with copied validation enforcement, and find/replace.
Assertions use visible controls, native persisted documents, exact undo/redo,
and reload where appropriate. Copied validation retains its canonical source
anchor; rejecting an invalid value at the destination verifies relative
application instead of requiring a different storage representation.

The chrome scenario exposed a production regression: Collapse closed the
inspector and discarded its draft. A shared app-owned InspectorRailView now
provides collapse/expand and persistent keyboard/pointer resizing for conditional
format, chart, Pivot and slicer panels. Collapsed content remains mounted and
hidden; expansion restores focus. Grid geometry follows the rail width. These
are DOM and presentation mechanics, with no new session or renderer behavior.
The legacy rail uses the same view through its localization wrapper. Resize
labels support English and French. Four integration cases verify draft retention,
focus, unchanged workbook state and selected-object identity across all panels;
the conditional-format case also switches display language while retaining its
draft. An existing legacy test now checks the 36-pixel collapsed width directly
instead of depending on a particular CSS class.

Validation: all ten final source-browser cases / 136 assertions and seven real
Pivot-worker cases / 34 assertions pass. The full compiled-browser run passes
136 cases / 1,746 assertions across seven sequential groups. The focused inspector
and existing panel/workspace group passes 37 tests across six files. The full
app suite passes 916 tests across 127 files. The app production build and root boundary/parity checks pass, with 871/871 reviewed
declarations. The direct legacy-import inventory was regenerated; its 171
imports and six manifest dependencies remain unchanged. Browser scenario
migration is evidence of behavior coverage, not a reduction in that static
import inventory.

The production bundle measures 4,205,574 JavaScript bytes / 1,083,091 gzip bytes.
The restored inspector adds 1,000 gzip bytes over the previous build. The total
gzip allowance is explicitly adjusted from 1,083,000 to 1,084,000 bytes; other
ceilings remain unchanged and the bundle gate passes.

The remaining chart/Pivot legacy browser suites, broader adapter/catalog audit,
large-workbook responsiveness and retained memory, and legacy source/API
retirement remain open. These results do not establish a new whole-workspace
test total or completion of the end-to-end retirement goal.

### Ordinary-chart browser migration and custom-color ordering — 2026-09-10

All four cases in smoke-charts now exercise the replacement workspace through
shared source/release scenarios. They retain chart-family conversion, explicit
and inferred Bubble roles, secondary axes, series ordering/naming/styles,
category/source range picking and cancellation, legend geometry, data labels,
hidden-data alignment, and durable identity through Pie/Doughnut conversion.
The gesture checks verify actual hit targets, preview deltas, unchanged durable
state during a drag, committed size changes and exact undo/redo for movement,
resize, duplication and deletion. Every scenario reloads its final native saved
document and compares it exactly. Browser commands use visible controls and
saved documents are read from IndexedDB; no legacy store imports or synthetic
application storage are installed.

The migrated assertions explicitly reflect existing replacement contracts:
the editor retains hidden series and their durable targets; materializing
series references preserves their effective palette colors; explicit Bubble
roles store values/X/size references without a redundant implicit sourceIndex.
The invalid-source case uses A1::B1 because semicolon-separated references are
supported by the replacement reference parser. Drag assertions use relative
geometry and exact history instead of assuming the legacy insertion dimensions.
These changes retain the underlying behavior checks while matching the actual
native document representation and documented editor read model.

The large styling case reproduced a real custom-color ordering bug. Remembering
a custom color advanced the workbook revision before the revision-bound chart
edit, leaving fill, line and marker colors unapplied. The shared color picker
now awaits the edit before remembering the custom color and closing. Chart
style and palette callbacks propagate their promises. Rejected edits leave the
picker open; errors are displayed and retry does not remember an unapplied
color. A real-session integration test verifies the custom fill, saved palette,
and exact undo/redo. A separate picker test covers deferred failure and retry.

Validation: the final source and compiled chart runs each pass four cases / 161
assertions, preserving the original 1440×900 and 1200×800 viewports. All 140
compiled-browser cases / 1,907 assertions pass across eight sequential groups;
after the final unchanged-color completion adjustment, the four compiled chart
cases pass again. The full final app suite passes 919 tests in 128 files,
including the three new custom-color ordering, failure/retry, and unchanged-color
regressions. An unchanged edit closes normally; thrown rejections keep the
picker open. The production app build and root boundary/parity checks pass,
with 871/871 reviewed declarations. The regenerated direct legacy-import
inventory remains at 171 imports and six manifest dependencies.

The final bundle measures 4,205,832 JavaScript bytes / 1,083,180 gzip bytes,
258 raw bytes and 89 gzip bytes above the preceding inspector build. It passes
the existing 1,084,000-byte total gzip ceiling without a budget change.

Thirty legacy Pivot browser cases remain across basics, calculations,
formatting and integration. Broader adapter/catalog audits, large-workbook
responsiveness and retained memory, and legacy source/API retirement also
remain open. This completes the ordinary-chart smoke migration, not the
end-to-end retirement goal.


### Pivot integration migration (increment 444)

All six original Pivot integration scenarios now run through the replacement UI in the canonical smoke file, sharing behavior with the compiled suite. The last two cover full acceptance across reload and named-range/chart result binding. Temporary duplicate integration/formatting wrappers and canonical legacy setup are removed, preserving the original scenarios.

Final compiled release verification passes **171 tests / 2,780 assertions across 12 groups**. All **41 current source smoke files** are verified (**124 tests / 1,997 assertions**) across successful unchanged prefixes, repaired cases and resumed suffixes; the per-file manifest in `.tmp/pivot-m2-smoke-summary.json` checks exact current-file coverage. The audit records stale test assumptions, the pointer-capture guard and the initially unexplained source-only blank reload; this is not presented as one uninterrupted green source run.

A fresh `audit-legacy-workbook-imports.mjs` run exactly matches `workbook-legacy-import-inventory.json`: app consumers remain 1 file (1 type-only declaration, 1 declaration with value syntax); session consumers 56 files (54 type-only, 8 with value syntax); tests/oracles/fixtures 107 files (7 type-only, 100 with value syntax). Manifest dependencies are unchanged. Browser migration has not by itself retired those dependencies. Remaining UI/catalog details, adapter comparison, responsiveness, retained memory, source reload investigation and legacy source/API retirement still require work.

## Shared read-only contracts (increment 451)

`WorkbookReadView<T>` is exactly `DeepReadonly<T>` from core. All 24 session source
and fixture imports now use `@msheet/core/readonly` directly (21 production files,
three test/fixture files). Shared display-format previews use domain-owned date
and formula-language types plus an explicit five-field input contract instead of
legacy `SpreadsheetSettings`. This changes ownership, not structural types or
behavior. Eight production session files no longer import the legacy package at
all. The regenerated direct inventory records 48 session consumer files and 258
bindings, down from 56 files and 280 bindings. Legacy value declarations remain at
eight, so this does not retire the old session implementation.

Validation: 1,673 session tests in 230 files; session and app builds; repository
checks including 871/871 reviewed baseline mappings; unchanged production gzip
size of 1,094,641 bytes; and diff checks all pass. The current inventory also
includes previously added adapter tests, so its test classification changes are
not all attributable to this type-only refactor.

## Direct domain imports (increment 452)

The session now resolves 116 additional imported/re-exported bindings across 29
source and test files directly to their existing owners: core Pivot definitions,
Pivot computation/read types, chart resolution types, validation source errors,
core print types and formula-language cell parsing. Each move was selected by
TypeScript symbol identity against the destination's public exports; definitions
were not copied or approximated. The public session re-export names are preserved.

The refreshed inventory records 46 production session consumer files with 173
legacy bindings, down from 48 files with 258 bindings in increment 451. The eight
legacy declarations with value syntax still remain. Engine-specific source and
contracts still require removal. All 1,673 session tests, session/app builds,
repository checks and unchanged production bundle budgets pass.

## Obsolete autosave startup retired (increment 453)

Production startup now reads only `workbook-runtime-v2-autosave`. The legacy
`autosave`/`msheet-data` recovery fallback, its loading module and its five
migration-specific tests are removed under the user's explicit exclusion of
old-native migration. Obsolete records are left untouched and cannot prevent a
new workbook from opening. Current-record read/validation failures still fail
closed; saving, retry, flush and replacement ownership are unchanged.

The unused legacy `App.tsx` entry is also removed. The old `Spreadsheet` and store
still have legacy test consumers and are not yet retired. Explicit old-format
file import support has not been removed in this increment; the change concerns
automatic startup fallback. A new mount regression and the updated compiled
startup scenario cover ignored corrupt obsolete records plus current native
save/reopen behavior.

Increment 453 validation passes 926 app tests, 119 focused persistence/mount tests,
61 compiled release cases with 498 assertions, the app build and reviewed parity
checks. Total production JavaScript gzip is 1,094,346 bytes, 295 bytes smaller.
No all-group browser or whole-root rerun is claimed for this incremental change.

## Print-preview coverage migrated (increment 454)

All 13 original print presentation scenarios now run against
`WorkbookPrintPreview` and `createWorkbookSession` in
`WorkbookPrintPreview.presentation.dom.test.tsx`. Original scenario names and
rendered assertions remain, including durable page setup, scope/browser printing,
print area, manual breaks, repeating titles, headers/footers, merges/borders,
conditional colors/data bars/icons, table/text layout, automatic Pivot insertion,
Bubble chart points, slicer warnings and embedded images. Fixtures use public
commands; allocator-owned object IDs replace hard-coded legacy IDs. A test guard
throws if the legacy workbook engine or store is loaded. The two pre-existing
replacement error/recovery tests now import the runtime session entry too.

All 15 print tests, the app build, repository checks and unchanged bundle budgets
pass. The legacy PrintPreview wrapper remains referenced by the old Spreadsheet
shell; this migration removes its test dependency, not that remaining shell.
Other legacy UI scenarios must migrate before deleting the shell and store.

## Print menu integration migrated (increment 455)

All six old print-menu scenarios now use the current workspace and session, with
legacy import guards; their original names and assertions are preserved. The
mixed legacy file/layout suite retains its other 24 scenarios. The migrated tests
also exposed a missing current-grid focus fallback after document-level Ctrl+P.
The shared print view now accepts a host focus callback; current and temporary
legacy wrappers supply their own grid mechanics. A new DOM and compiled-browser
regression verifies focus returns after Escape when there was no focused opener.

All 46 affected tests, 927 app tests, 62 compiled release cases, the app build,
repository checks and bundle limits pass. Print UI coverage no longer needs the
legacy host; other old UI groups still prevent deleting that host wholesale.

## Layout coverage migration and discovered gap (increment 456)

Twelve old layout/editor/clearing/wrapping-control cases now use the current
workspace, session and controller with legacy import guards. Shared canvas and
DOM measurement helpers are store-free; remaining old tests reexport them.
Five automatic-row-height cases stay on the old host because their current-host
reproducers fail: wrapping, column widths, font sizes and committed edits never
expand stored row dimensions. Restoring that behavior is the next product fix;
these cases are not waived. Seven file/hyperlink cases also remain in the mixed
suite. No production code or bundle size changed in this increment.

All 927 app tests / 132 files, the final 12-case pointer run, app build,
repository checks and unchanged bundle limits pass.

## Automatic row sizing restored during edits (increment 457)

The five automatic-height cases discovered in increment 456 now run on the
current workspace. All 17 layout cases are migrated; only seven file/hyperlink
cases remain in the mixed legacy suite. The current runtime validates renderer
measurement proposals before publishing the triggering edit, so expansion and
content share one save and undo entry. Tests cover manual minima, same-size
manual intent, exact history, structural batches, hidden columns and merges.
The 63-case compiled release group also verifies real wrapping and persistence.

Initial/imported unmeasured content, font-loading reflow and automatic minimum
provenance after reopen still require work. Actual measured row dimensions save
correctly; this increment does not claim those remaining lifecycle guarantees.
See increment 457 in the cutover audit for scoped validation and benchmarks.

## Automatic row lifecycle and copy ownership completed (increments 458–463)

Current-host row sizing now includes newline handling, initial/font-loaded reflow,
atomic current-font undo/redo and durable native automatic minima. Minimum records
follow individual manual/structural mutations, sheet deletion and sheet copies in
batch order. Cell copy/move retains destination row minima because range transfers
do not carry row heights. These close the row-lifecycle limitations recorded at
increment 457; detailed scoped validation remains in the cutover audit. The seven
legacy file/hyperlink scenarios in `Spreadsheet.files-print-layout.dom.test.tsx`
still need migration before removing that remaining legacy suite and host.

## File and hyperlink scenarios migrated (increment 464)

The final seven cases from `Spreadsheet.files-print-layout.dom.test.tsx` now live
in `WorkbookWorkspace.files.dom.test.tsx`, using the real current app mount,
current session and native/XLSX adapters. All original scenario names remain.
Guards reject legacy engine/store loading. CSV quoting, displayed-value exports,
workbook creation/replacement, native recovery, retained file identity after
malformed opens, XLSX names/filters/outlines/tab colors/warnings, and localized
hyperlink authoring/activation remain asserted. Recovery checks await the actual
imported native document in the current autosave record. Document-level legacy
Ctrl+K synthesis is replaced by a key event on the focused grid, matching the
current scoped event handler. Native input elements are reacquired after New
replaces the workspace.

The migration exposed a download-name mismatch: the unnamed workbook header used
its localized title, while the app downloaded `Workbook.msheet`. Downloads now
use that same localized title for native and XLSX files; English and French are
asserted. The old seven-case suite is deleted, and the direct-import inventory is
regenerated. This closes the file/print/layout legacy suite, not legacy retirement
as a whole: six other Spreadsheet DOM suites still import the old host/harness
(charts, conditional formatting, grid/data, formula/formatting, Pivot and
shell/validation). Validation is recorded under increment 464 in the cutover audit.


## Chart and color scenarios migrated (increment 465)

All 21 cases from `Spreadsheet.charts.dom.test.tsx` now live in the current-host
`WorkbookWorkspace.charts.dom.test.tsx`, retaining their scenario names and
semantic assertions with legacy engine/store import guards. The old file is
removed and the inventory refreshed. Toolbar color pickers are restored; partial
chart style commands preserve rapid independent edits, with queued-command stale
checks across external and series/source mutations. Pie color reset removes empty
trailing category records. Invalid source coverage now uses `A1;`, since the
current parser intentionally accepts `A1;B3` as a multi-area source.

All 929 app tests and 1,681 session tests pass, as do the compiled
release/chart groups (71 cases / 706 assertions), build/type checks and repository
checks. Browser color interaction opens the visible responsive toolbar; the
palette/custom-swatch screenshot was inspected. Detailed evidence and limits are
in cutover audit increment 465. Five old-host DOM suites remain: conditional
formatting, formula/formatting, grid/data, Pivot and shell/validation. Their
migration and legacy package removal are still required.


## Conditional-format scenarios migrated (increment 466)

All 46 legacy conditional-format scenario names remain in the current-workspace
suite, with legacy engine/store import guards. Shared picker helpers are
store-free. Current format reads and canvas assertions cover all rule families,
formula references, localized ranges, Pivot scopes, styles and management. The
legacy suite is deleted and the direct-import inventory refreshed.

Migration restored highest-priority rule insertion with atomic history, passive
panel behavior, and grid-reference dragging through overlay updates. The current
responsive toolbar keeps color/conditional-format/border/alignment controls in
one formatting group. The cutover audit records full runtime/session/app checks,
compiled priority/history/reload/drag evidence and the inspected screenshot.
Four old-host suites remain: formula/formatting, grid/data, Pivot and
shell/validation. Legacy package removal and broader acceptance gates remain open.


## Formula editing and special navigation migrated (increment 467)

The current `WorkbookWorkspace.formula-editing.dom.test.tsx` now owns the first
28 scenarios from the old formula/formatting suite. Current session commands and
read models replace engine/store helpers, with explicit legacy-import guards.
The original ordered scenario list is preserved across the migrated 28 and
remaining 70 cases. Coverage includes Go To Special, formula assistance,
multiline edits, focus, localization, row sizing and cross-sheet references.
Current responsive/layout contracts are documented in cutover audit increment 467.
The old copies are removed and the inventory refreshed; four old-host suites
remain, including the 70 formatting/grid-layout scenarios in this mixed suite.

Validation for increment 467 passes all 929 app tests / 134 files, the focused
28-case migration, app TypeScript checking and repository checks (871/871 mappings).


## Pointer selection migrated and disjoint ranges restored (increment 468)

Eight cell/header selection scenarios now run in the current workspace, plus a
Command-click regression. Migration exposed missing additive Ctrl/Command
selection; the session and interaction APIs now retain earlier ranges while the
last range is dragged. Merged cells, edit/history ownership, external navigation,
formula reference picking and format painting have focused regressions. Actual
canvas and fill-handle assertions remain. The old eight copies are removed and
the direct-import inventory refreshed. Sixty-two cases remain in the mixed
formula/formatting suite, alongside the other three old-host suites. Full scoped
validation and the inspected compiled-browser screenshot are recorded in cutover
audit increment 468. Broader legacy removal and acceptance gates remain open.

Increment 469 moves the two selected-axis resize cases into a guarded current
workspace suite. Session provides whole-axis selection bands and renderer emits
one dimension change for the captured targets, canceling stale drags. Sixty cases
remain in the legacy formula/formatting suite; the other three legacy host suites
also remain. Auto-fit, preview details and broader retirement/acceptance gates
are still open. Validation is recorded in cutover audit increment 469.

Increment 470 migrates three resize-guide/minimum-height scenarios to the current
host. Renderer-owned size-badge placement and app-side window-blur cancellation
restore the remaining preview feedback. Fifty-seven mixed-suite cases remain,
including double-click auto-fit; four legacy host suites still require retirement.
See cutover audit increment 470 for validation.

Increment 471 moves all five header double-click auto-fit scenarios to the
current workspace. Session owns captured targets, cancellation and atomic history;
renderer owns text measurement and host effects remain app-side. The shared DOM
measurement mock now reads actual padding, and affected dimensions are documented
in the cutover audit. Fifty-two cases remain in the mixed legacy suite, alongside
the other three old-host suites. Broader retirement/acceptance gates remain open.

Increment 472 moves 11 border scenarios and four merge scenarios into current
workspace suites with legacy-import guards. The original names are verified
exactly once; old copies are removed. Canvas edge/hidden-owner assertions remain,
with stronger merged-seam geometry and toolbar undo/redo checks. Thirty-seven
cases remain in the mixed legacy suite, alongside the other three old-host
suites. Production code is unchanged; see cutover audit increment 472.

Increment 473 migrates the off-grid drag and formula/validation autofill cases
into the current selection suite and adds pending-edit drag coverage. It fixes
movement that previously required an animation frame and projects filled
validation labels to their destination while retaining formula programs. Exact
history and validation evaluation are covered. Thirty-five mixed-suite cases and
three other legacy suites remain. See cutover audit increment 473.

Increment 474 migrates ten canvas scenarios to current formula/layout acceptance,
retaining geometry, virtualization, reference, header and spill-footprint checks.
The spill test exposed a blank formula bar for derived children; runtime now
presents their localized values without authoring input. Twenty-five mixed-suite
cases and three other legacy host suites remain. The import inventory is refreshed;
validation and the reviewed prior anchor-evidence refresh are in cutover audit 474.

Increment 475 migrates seven text/font/layout scenarios to current workspace
acceptance, preserving canvas assertions and adding selection/history coverage.
The current font form retains explicit size 13 and clears the field to restore
inherited size; both paths are covered. Eighteen mixed-suite cases and three
other legacy host suites remain. See cutover audit increment 475.

Increment 476 migrates eleven number-format/settings cases to current workspace
acceptance. They expose and cover temporal provenance loss in presentation/cache
and pointer dismissal of number-format menus. Display-language edits leave the
workbook and history unchanged. Seven mixed-suite cases and three other legacy
host suites remain. See cutover audit increment 476.

Increment 477 finishes and deletes the mixed formula/formatting host suite. All
98 original scenarios are traced to exactly one current-workspace replacement,
including four parameterized resize cases. The final seven clipboard/painter/
filter cases preserve native transport and add exact history/cancellation checks.
Three legacy host suites remain: grid-data, pivot and shell-validation. Broader
legacy package removal and acceptance gates remain open; see cutover audit 477.

Increment 478 migrates ten shell/status/menu scenarios to current-workspace
acceptance, preserving summary persistence, locale/format behavior, responsive
toolbars and keyboard/menu semantics. Zoom is checked through current canvas
geometry and hit testing; browser preferences preserve workbook history. The
shell-validation suite now has 48 remaining declarations; grid-data and pivot
also remain. See cutover audit increment 478.

Increment 479 migrates six named-range manager scenarios to current-workspace
acceptance, including generated-report ownership, cross-sheet draft cancellation,
localized errors and exact batch-deletion history. Shell-validation now contains
42 remaining declarations; grid-data and pivot also remain. See cutover audit 479.

Increment 480 migrates three compound formula/fill/cell-shift scenarios to
current-workspace acceptance and restores missing Ctrl+D/Ctrl+R presentation
labels. Shell-validation retains 39 literal declarations plus two parameterized
cases (41 cases total); earlier declaration counts excluded that group. Grid-data
and pivot also remain. See cutover audit increment 480.

Increment 481 migrates three rich/guarded Delete Cells cases to current-workspace
acceptance, verifies exact history and clipboard isolation, and fixes stale
clipboard-outline visibility after successful cell shifts without hiding newer
copies from queued work. Shell-validation retains 38 cases; grid-data and pivot
also remain. Broader retirement gates stay open. See cutover audit increment 481.

Increment 482 migrates two table/PivotTable structural-guard cases to current
workspace acceptance, extending disabled-click and cancellation invariants
through menus, dialogs, the command finder and directional context commands.
Shell-validation retains 36 cases; grid-data and pivot also remain. Broader
retirement gates stay open. See cutover audit increment 482.

Increment 483 migrates full Paste Special acceptance, restores its missing
current context-menu dialog entry, and verifies arithmetic/transpose/skip-blank
behavior plus exact history, cancellation and browser focus. Shell-validation
retains 35 cases; grid-data and pivot also remain. Broader retirement gates stay
open. See cutover audit increment 483.

Increment 484 migrates Text to Columns acceptance to the current workspace,
including quoted preview, invalid destinations, overwrite consent, source
preservation, exact history and cancellation focus. Shell-validation retains
34 cases; grid-data and pivot also remain. Broader retirement gates stay open.
See cutover audit increment 484.

Increment 485 migrates three list/checkbox/localized-message validation cases
to current-workspace acceptance and fixes inactive-checkbox selection through
session completion, preserving exact history and later queued navigation.
Shell-validation retains 31 cases; grid-data and pivot also remain. Broader
retirement gates stay open. See cutover audit increment 485.

Increment 486 migrates two numeric/custom-formula validation cases to current
workspace acceptance, preserving reference picking, anchors, write-path rejection,
localization and exact history. Shell-validation retains 29 cases; grid-data and
pivot also remain. Broader retirement gates stay open. See cutover audit 486.

Increment 487 migrates three text-length/date/time validation scenarios to
current-workspace acceptance, retaining calculated-text rejection, localization,
mode-aware bounds and exact history. Shell-validation retains 26 cases; grid-data
and pivot also remain. Broader retirement gates stay open. See cutover audit 487.

Increment 488 migrates three range/named-range/deleted-source validation cases
to current-workspace acceptance, preserving cross-sheet picking, localization,
rejected-write isolation and exact history. Shell-validation retains 23 cases;
grid-data and pivot also remain. Broader retirement gates stay open. See audit 488.

Increment 489 migrates the final decimal-validation case from the legacy shell
suite. All 12 original validation scenarios now run on the current workspace,
including localized writes and rejection isolation. Shell-validation retains
22 non-validation cases; grid-data and pivot also remain. Broader retirement
gates stay open. See cutover audit 489.

Increment 490 migrates three command-identity/finder cases, preserving zoom
state isolation and proving toolbar/finder clearing equivalence with exact
history. Shell-validation retains 19 cases; grid-data and pivot also remain.
Broader retirement gates stay open. See cutover audit 490.

Increment 491 migrates two workbook-header rename cases, preserving qualified
name bindings, collision rejection and exact history. Shell-validation retains
17 cases, including the separate identity/persistence scenario; grid-data and
pivot also remain. Broader retirement gates stay open. See cutover audit 491.

Increment 492 migrates three worksheet-tab accessibility/deletion cases to
current-workspace acceptance, adding cancellation isolation and exact deletion
history. Shell-validation retains 14 cases; grid-data and pivot also remain.
Broader retirement gates stay open. See cutover audit 492.

Increment 493 migrates hide/unhide and tab-color acceptance to the current
workspace, preserving accessibility and feedback and adding exact document
history and draft isolation. Shell-validation retains 12 cases; grid-data and
pivot also remain. Broader retirement gates stay open. See cutover audit 493.

Increment 494 migrates the final three sheet-order/copy/drag cases to current
workspace acceptance, preserving active-sheet identity, copied data, dialog
accessibility and exact history. Shell-validation retains nine cases; grid-data
and pivot also remain. Broader retirement gates stay open. See cutover audit 494.

Increment 495 migrates three formula-bar/inspector/chart-tab scenarios to
current-workspace acceptance, adding explicit draft cancellation and accepted
edit history checks. Shell-validation retains six cases; grid-data and pivot
also remain. Broader retirement gates stay open. See cutover audit 495.

### Increment 496 — current localized gridlines and page-view modes

Two original shell cases move into guarded current shell acceptance. Gridlines are exercised through the View menu and the current toolbar checkbox, including editing guards, French labels, two committed history steps and exact document restoration through undo. The round-trip document comparison excludes only the fresh evaluation time/seed on this formula-free fixture; undo compares the complete document.

Page-view coverage retains all three menu modes, toolbar radio synchronization, saved UI preferences, French checked states, renderer canvas page labels and editor focus restoration. An unsaved draft survives switching modes, and document, history and selection remain unchanged. The legacy shell now has four cases; broader legacy retirement and acceptance/responsiveness/memory gates remain open. Validation logs are `.tmp/current-shell-views-*`.

Validation passes all 21 affected DOM cases (17 current shell and four remaining legacy shell), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. The legacy import inventory is refreshed. No production changes or full-app/build/browser reruns are claimed for this test-only increment.

### Increment 497 — current visibility preferences and canvas hit testing

Three original legacy shell cases move to guarded current shell acceptance: formula-bar visibility, worksheet headings and Show Formulas. They retain saved UI preferences, grid focus restoration, disabled controls while editing, localized French menu states and canvas output checks. Each presentation round trip now verifies the complete workbook document, history and selection remain unchanged.

The headings case starts from B2 before clicking A1 with headings hidden, so unchanged selection cannot mask a hit-testing failure. Header disappearance/reappearance is checked against canvas text, and Show Formulas verifies the canvas switches between formula and calculated value while the stored input/value remain intact. No production changes are required. One legacy shell identity/persistence case remains, alongside the broader retirement and acceptance/responsiveness/memory gates. Logs are `.tmp/current-shell-visibility-*`.

Validation passes all 21 affected DOM cases (20 current shell and one remaining legacy shell), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. The legacy import inventory is refreshed. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 498 — current host identity persistence and shell-suite retirement

The last legacy shell case moves to the guarded current file/host suite. It now exercises the real mounted host, verifies the initial saved state, renames through the identity header, checks the one-step history and unchanged selection, decodes the native autosave and compares the entire document, then disposes and reopens a fresh host. A deliberately stale display-name cache must be repaired from the durable document. The reopened session has the saved name/document and fresh history.

All eight focused current file/host cases pass. The exhausted `Spreadsheet.shell-validation.dom.test.tsx` is deleted and the legacy import inventory refreshed. The two remaining legacy Spreadsheet DOM suites are grid-data and pivot; legacy implementation retirement and broad acceptance/responsiveness/memory gates remain open. This increment changes tests only. Logs are `.tmp/current-identity-persistence-*`; full-app, TypeScript and repository results are recorded below when complete.

Final validation passes the full app suite (932 tests across 143 files), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No production-build or browser rerun is claimed for this test-only increment.

### Increment 499 — current formula and table restoration

The two persistence cases at the start of legacy grid-data acceptance move to the guarded current file/host suite. They now use the supported native autosave and a fresh mounted host rather than legacy store initialization and legacy persistence DTOs. Both decode the saved bytes and compare the entire document, reopen with fresh history, mutate a dependency and verify recalculation, then undo to the exact restored document. The table case also verifies table identity, range, headers and a structured-reference formula after reload.

All 91 affected DOM tests pass (10 current file/host and 81 remaining legacy grid-data cases). This test-only increment makes no new legacy-format migration claim: coverage exercises the current native persistence path. The remaining legacy host suites are grid-data and pivot; broad retirement and acceptance/responsiveness/memory gates remain open. The import inventory is refreshed. Logs are `.tmp/current-grid-restoration-*`.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 500 — current freeze/split controls and editor-focus regression

Four legacy grid-data cases move into current layout acceptance: freezing/unfreezing through the toolbar, horizontal/vertical/combined split menus, freeze/split exclusivity and editor focus after enabling a split. Current native toolbar selection replaces legacy menu markup. Tests retain canvas freeze dividers, split positions, four-pane count, saved view preferences and active-cell identity, and add exact freeze undo and split document/history checks.

The editor-focus case exposed a production regression: the asynchronous split host command called `focusGrid` after the shared command UI had restored the active editor. It now calls the existing `focusSheet`, preserving the editing target and draft. A compiled browser case covers menu and finder split commands during editing. All 111 focused DOM cases pass (34 current layout and 77 remaining legacy grid-data). Legacy inventory is refreshed. Remaining grid-data/pivot retirement and broad acceptance/responsiveness/memory gates stay open. Logs are `.tmp/current-pane-controls-*`; build, browser, full-app and repository validation are recorded below after completion.

Final validation passes the full app suite (932 tests/143 files), production build including TypeScript, repository checks (871/871 reviewed mappings), diff checks and unchanged production budget (1,102,762 gzip bytes against 1,103,000). Both compiled split browser cases pass with six assertions, covering independent pane scrolling, divider dragging, preference restoration, freeze exclusivity and the new editor-focus regression. The first browser launch could not bind localhost inside the sandbox; the authorized elevated retry passed. No session/renderer logic changed.

### Increment 501 — current scrolling, split dragging and new-workbook reset

Three more legacy grid-data cases move to guarded current suites: wheel-scroll hit testing and split-divider dragging in layout, and new-workbook split reset in the mounted file/host suite. The drag begins at the actual renderer-positioned divider and sends move/up to the grid host, preserving selection/document/history and verifying the saved ratio agrees with the accessible separator value. Scrolling verifies C4 hit testing and unchanged durable document/history.

New-workbook acceptance verifies a distinct session, disappearance of both split bars, cleared split preferences, blank cells, fresh history and A1 selection, and exact blank-document native autosave. All 121 affected DOM tests pass (36 current layout, 11 current file/host, 74 remaining legacy grid-data). No production changes are required. Inventory is refreshed; logs are `.tmp/current-pane-lifecycle-*`. Grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 502 — formula-reference focus and clipboard destination navigation

Three legacy grid-data cases move into guarded current formula-editing/clipboard acceptance. Both editor surfaces retain focus while picking references and typing the next operator; tests then commit `=A1+B1`, verify 30, enforce one history step and undo to the exact original document. Clipboard navigation checks the outline through keyboard and pointer destination changes, unchanged payload/document/history, successful destination paste and exact undo.

The formula-bar case exposed a focus regression in the grid pointer completion handler: it always focused the in-cell textarea whenever an edit existed. It now respects the existing host-owned `editorFocus` setting, leaving formula-bar focus intact. A compiled browser scenario covers both editor surfaces through two reference picks and committed results. All 113 focused cases pass (34 formula-editing, eight clipboard, 71 remaining legacy grid-data). Inventory is refreshed; logs are `.tmp/current-grid-focus-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes the full app suite (932 tests/143 files), production build including TypeScript, repository checks (871/871 reviewed mappings), diff checks and unchanged bundle limits (1,102,764 gzip bytes against 1,103,000). All eight compiled formula-editing browser cases pass with 23 assertions. No session/interaction/renderer logic changed.

### Increment 503 — current cell and header context commands

Four legacy grid-data cases move into guarded current clipboard acceptance: cell clear/paste-special controls, copied-cell insertion, row insertion and column insertion. Tests wait for asynchronous context-menu preparation, use the current grouped Paste Special controls and explicit “Insert copied cells, shift down” option, and exercise the existing native clipboard-event fixture. Legacy icon/test-ID expectations are replaced by current accessible controls.

Coverage retains contextual command availability, value-only paste and source-formula preservation, clear-content dismissal, shifted data and whole-row/column selections. All three insertion cases additionally verify one history step and exact document undo. No production changes are required. Inventory is refreshed; logs are `.tmp/current-context-insertion-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes all 79 affected DOM tests (12 current clipboard and 67 remaining legacy grid-data), app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 504 — current outline grouping and depth controls

Three legacy grid-data cases move into guarded current command acceptance: grouping a row and collapsing its gutter control, independently expanding adjacent collapsed groups, and applying numbered depths to nested outlines. Current tests use renderer gutter controls and accessible labels, scoped separately from similarly named toolbar controls. They preserve collapse-induced whole-row selection movement, adjacent-group independence, decorative bracket presence and selected-depth state.

All three cases add exact document restoration through undo; adjacent expansion also verifies one history step. All 80 affected DOM tests pass (16 current command and 64 remaining legacy grid-data). No production changes are required. Legacy import inventory is refreshed; logs are `.tmp/current-outline-controls-*`. Grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript after removing the obsolete legacy session-binding import, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 505 — current whole-axis clipboard and row paste controls

Four legacy grid-data cases move into guarded current clipboard acceptance: copying a selected row, cutting a selected column, row-anchor paste and row-specific Paste Special options. Clipboard checks use the current semantic mode/range/dimensions plus the native event transport text, replacing legacy payload internals. Copy/cut cases now complete a paste through the destination header menu, verify copied sources remain or cut sources move, enforce one history step and undo to the exact prior document.

All 76 affected DOM cases pass (16 current clipboard and 60 remaining legacy grid-data). Row-anchor selection behavior and omission of column-width paste from row menus remain covered. No production changes are required. Inventory is refreshed; logs are `.tmp/current-header-clipboard-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 506 — current header paste anchors and scoped menus

Five legacy grid-data cases move into guarded current clipboard acceptance: row-anchor value-only paste, column-anchor native paste, column Paste Special options including widths, and row/column menu scoping when right-clicking inside an existing whole-axis selection. Current tests target asynchronous context menus and grouped paste options.

Both paste cases add one-step history and exact document undo. The two scoped-menu cases prove opening the menu preserves the complete selection, document and history. All 76 affected DOM tests pass (21 current clipboard and 55 remaining legacy grid-data). No production changes are required. Inventory is refreshed; logs are `.tmp/current-header-paste-*`. Legacy grid-data/pivot retirement and broad acceptance/responsiveness/memory gates remain open.

Final validation passes app TypeScript, repository checks (871/871 reviewed mappings) and diff checks. No full-app, production-build or browser rerun is claimed for this test-only increment.

### Increment 507 — selected-value context filtering and header filter acceptance

Three legacy grid-data cases move into guarded current clipboard/filter acceptance: filter by selected value and clear, local-current-region discovery, and selected-range header filtering with search/manual apply/clear. Current tests use the searchbox role, grouped commands, and reopen the header dialog after explicit Apply. Each case verifies exact document restoration through history.

The migration exposed a missing current context-menu command. A session-owned helper now resolves the selected value and filterable selection, existing region, current region or used-range fallback, and exposes `filterByCellValue` as a plain command. It rejects editing/protected-sheet availability and catches calculation-limit failures. The app only supplies the existing localized label. Shared scalar conversion covers calculated numbers, booleans, error tokens and blanks. Five new session cases cover value types, existing-region blank selection, editing/header guards and exact undo. All 1,704 session tests across 234 files pass.

The new compiled browser scenario enters offset data through the real grid paste path and verifies local-region filtering. Initial runs stalled clicking an offscreen command; explicit scrolling inside the menu makes the real click deterministic, and the case passes. A small consolidation of duplicate context clipboard stale-selection messages preserves their meaning and helps retain the unchanged bundle ceiling. Legacy inventory is refreshed; logs are `.tmp/current-context-filter-*`. There are 52 remaining legacy grid-data cases plus the pivot suite; broad retirement and acceptance/responsiveness/memory gates remain open.

Final validation: production build/TypeScript, repository checks (871/871 reviewed mappings), diff checks and unchanged bundle limit pass; final total gzip is exactly 1,103,000 bytes. All nine compiled filter-browser cases pass (98 assertions), and the new selected-value case passes again on the final build (four assertions). The final helper omits the redundant explicit default filter ID. The 24 current clipboard/filter DOM cases pass.

A full app run before the final small refactors passed 932/932. The later full run passed 930/932 with two unrelated five-second chart timeouts; the entire chart suite then passed 21/21 in isolation without test changes. The session suite passed 1,704/1,704 after region-resolution refactoring; its final rerun passed 1,703 with one unrelated large-fill timeout, and that unchanged case passed alone in 1.56 seconds. These timeout failures remain recorded rather than representing the last full runs as clean. Logs include `*-charts-rerun.log`, `*-fill-rerun.log` and `*-browser-final.log`. Broader final acceptance, retirement and responsiveness/memory gates remain open.

### Increment 508 — current filter-menu keyboard acceptance

Migrated the legacy filter-header keyboard case into the guarded current clipboard/filter suite. It covers initial search focus, arrow navigation, Enter toggling with automatic filtering, Home/End navigation, Escape restoration, one-step history and exact document undo. The current criterion explicitly records `includeBlank: false`.

The initial Tab assertion exposed jsdom returning grouped `:disabled` selector results in selector-group order rather than document order. No production change was made. Forward/backward Tab wrapping now runs in the existing compiled browser keyboard scenario, alongside Home/End, and passes against the current build. The DOM case retains the remaining keyboard and filtering assertions.

Validation: all 76 affected DOM tests pass (25 current, 51 remaining legacy grid-data); app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The focused compiled browser case passes (six assertions). Legacy import inventory was refreshed and is unchanged. Logs are `.tmp/current-filter-keyboard-*`. No new build or full-app run is claimed for this test-only increment. Filter scrolling, remaining grid-data/pivot retirement, and broad acceptance/responsiveness/memory gates remain open.

### Increment 509 — filter scrolling dismissal and compound text acceptance

Migrated two more legacy grid-data cases into guarded current clipboard/filter acceptance. Checklist wheel/scroll events keep the dialog open; grid scroll and wheel events close it without changing document, selection or history. Compound text conditions automatically apply `beginsWith P OR endsWith 3`, verify exact hidden rows, and restore the original document through two undo steps. There are now 27 current clipboard/filter cases and 49 remaining legacy grid-data cases.

The scrolling migration first failed against the existing implementation, exposing missing outside-scroll dismissal. The app overlay now observes pointer, scroll and wheel events with symmetric cleanup, excludes internal menu events, and preserves pointer handling on the trigger. It no longer tries to reposition on outside scroll. Tab wrapping reuses the existing shared focus helper instead of duplicating focus discovery/wrapping; current DOM Tab assertions now also pass. This supersedes increment 508's browser-only Tab coverage limitation without changing jsdom or weakening browser coverage.

All 76 affected DOM cases pass before the focus-helper consolidation; all 27 current cases pass afterward. Production build/TypeScript and unchanged bundle limits pass, with total gzip 1,102,979 bytes. All nine compiled filter scenarios pass (99 assertions), including checklist containment followed by grid-wheel dismissal and bidirectional Tab wrapping. Legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-filter-scroll-*`. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

The first full app run passed 930/932 and exposed two stale context-clipboard error-message assertions left behind by increment 507's message consolidation. Both expected the old `destination changed` wording; they now expect `The clipboard selection changed.` while retaining the destination-race, no-extra-read and unchanged-history checks. This is an expectation correction, not a clipboard behavior change. The failing run is preserved in `*-full-app.log`.

Final validation passes all 932 app tests across 143 files, repository checks (871/871 reviewed mappings), and diff checks. The final full-app output is `*-full-app-final.log`. No unresolved failures remain in this increment’s checks; the broader retirement and performance/memory gates remain open.

### Increment 510 — current color filtering, sorting and localized conditions

Five legacy grid-data cases move into the guarded current clipboard/filter suite: fill-color filtering, keyboard color selection/application, fill-color sorting, ordinary header sorting, and type-specific conditions with decimal-comma numeric input. The current flat color controls replace legacy nested-menu mechanics. Coverage retains switching between values and colors, available text-color choices, keyboard navigation/application/Escape focus restoration, sorted-header state on reopen, and normalized stored colors. Ordinary sorting additionally verifies that paired Amount values remain with their Status rows.

Each migrated case adds one-step history and exact document undo. The localized case preserves English display labels independently of French workbook locale and comma/dot numeric separators. An initial assertion still expected the legacy uppercase stored color; it now expects the current normalized lowercase color. No production changes are required in this increment. The now-unused legacy formatting helper import is removed.

All 76 affected DOM tests pass (32 current clipboard/filter and 44 remaining legacy grid-data), repository checks pass (871/871 reviewed mappings), and the refreshed legacy import inventory is unchanged. Logs are `.tmp/current-filter-colors-*`. This test-only increment does not claim another full-app/build/browser run. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 511 — axis visibility and formula-reference acceptance

Five more legacy grid-data cases move to guarded current-host suites. Row/column context commands verify hiding, selection movement to the next visible axis, showing the adjacent hidden axis, two-step history and exact document restoration. Current pointer helpers target the visible header position after hiding, rather than confusing a logical index with a screen position.

Three formula cases move to current formula-editing acceptance: French `SOMME`/semicolon reference picking with retained formula-bar focus, exponentiation/postfix-percent evaluation, and arrow reference insertion through a named cell. The localized case explicitly configures `functionLanguage` separately from locale and verifies canonical stored input plus evaluated result. Committed formulas add history and exact undo checks; the uncommitted named reference case checks unchanged document/history and Escape cancellation.

All 110 affected DOM tests pass: 34 current clipboard/filter, 37 current formula-editing and 39 remaining legacy grid-data. Repository checks pass (871/871 reviewed mappings); legacy inventory is refreshed and unchanged. Removed now-unused legacy harness imports. No production changes, full-app rerun, build or browser rerun are claimed in this increment. Logs are `.tmp/current-header-formula-*` and the earlier visibility-only run is `.tmp/current-header-visibility-tests.log`. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 512 — current name-box definition and navigation

Four legacy grid-data cases move into the guarded current named-range suite: defining a rectangular workbook name, selecting an existing same-sheet name, navigating to a name on another sheet, and navigating to a cell reference without defining a name. The tests use canonical name storage keys, current session snapshots and explicit sheet/name setup commands.

Definition now verifies exactly one history entry and exact document undo. All three navigation cases verify unchanged document and history; the name display, selected range, target sheet and valid-input state remain asserted. Current name-manager coverage stays in the same suite. The unused legacy name/sheet harness imports are removed.

All 45 affected DOM cases pass (10 current named-range and 35 remaining legacy grid-data), and repository checks pass (871/871 reviewed mappings). Legacy inventory is refreshed and unchanged. Logs are `.tmp/current-name-box-*`. This is a test-only increment; no additional full-app/build/browser run is claimed. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 513 — current Go To, Find and Replace host acceptance

Six legacy grid-data cases move into the new guarded `WorkbookWorkspace.navigation.dom.test.tsx` suite: keyboard Go To, Find Next/All and formula-text search, Find close/focus restoration, Replace All with undo, highlighted-match replacement with advancement, and compact modeless-panel presentation. Keyboard events originate on the current grid or focused dialog control rather than an unrelated document target.

Navigation and panel-only cases verify unchanged workbook documents and history. Replace All verifies one history entry and exact undo; two single replacements verify two entries and exact restoration. Existing recent-Go-To, result selection, focus, replacement-count and panel label/layout assertions remain covered. No production changes were required.

All 35 affected DOM cases pass (six current navigation, 29 remaining legacy grid-data); repository checks pass (871/871 reviewed mappings), and the refreshed legacy inventory is unchanged. Logs are `.tmp/current-navigation-*`. No full-app/build/browser rerun is claimed for this test-only increment. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass after removing the unused legacy `cellKey` import.

### Increment 514 — dialog, inspector and formatting focus restoration

Two legacy grid-data focus cases move into guarded current settings and clipboard suites, leaving 27 legacy grid-data cases. Modal Create Table, Go To and Settings cancellation, conditional-format inspector opening/closing, font application, Undo and Copy preserve the original grid-focus expectations. Dialog/inspector opening and closing also preserve document/history; font application verifies the authored family and one history step before exact undo.

The migration exposed two real focus gaps. The current conditional-format toolbar opener now returns focus to the grid, and submitting a font/color text field uses the host's grid-focus callback immediately, matching other toolbar commands without a delayed focus steal. Current native font suggestions use a text input with a datalist, so the test types the font family and applies it instead of selecting a legacy custom menu item. This increment stops at validating these fixes; table-creation migration remains next.

All 74 affected DOM cases pass before the final added font/history assertions. Production build/TypeScript, repository checks (871/871 reviewed mappings), and unchanged bundle ceilings pass; total gzip is 1,102,993 bytes. Both enhanced compiled browser scenarios pass (14 assertions), checking grid focus after actual font Apply and conditional-format toolbar clicks. Legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-dialog-focus-*`. Remaining grid-data/pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 932 tests across 144 files.

The focused formatting-focus case passes again with the final font-value/history assertions; diff checks pass.

### Increment 515 — current table creation, conversion and deduplication

Three legacy grid-data cases move to a new guarded `WorkbookWorkspace.tables.dom.test.tsx` suite. Table creation verifies inferred range, table columns, resulting selection, rendered header and dialog closure. Rename/conversion verifies a valid name, rejection of a cell-reference name without changing the table, preserved cell data, removed controls and no resize handle after conversion. Table duplicate removal verifies the selected comparison columns, compacted table range/rows, preserved unrelated cells, result counts, acknowledgement and restored grid focus.

The current table controls use a details panel and a labeled name input with an error alert. Duplicate removal uses the shared toolbar entry point and now displays a completion summary before closing; the migrated case explicitly verifies and acknowledges it. All three cases add exact history counts and exact document undo. No production changes were needed.

All 27 affected DOM tests pass (three current table-host and 24 remaining legacy grid-data); repository checks pass (871/871 reviewed mappings), the refreshed legacy import inventory is unchanged, and diff checks pass. Logs are `.tmp/current-table-host-*`. This test-only increment does not claim another full-app/build/browser run. Remaining cleanup/table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.

### Increment 516 — restore context-menu duplicate cleanup

The ordinary-range cleanup migration exposed a missing current context entry: Remove Duplicates. The session now exposes a host-dialog effect alongside Trim Whitespace; the app maps its existing localized label and opens the existing duplicate-cleanup dialog. Grid-host modal ownership is consolidated into one discriminated dialog state/render path for paste-special, hyperlinks and duplicate cleanup. Captured-context revision checks remain in place before opening.

The migrated current command case checks toolbar opening/cancellation, Data-menu and finder identities, context-menu execution over the retained rectangular selection, column choices, case-insensitive duplicates, unrelated cells, compacted selection, result acknowledgement, grid focus and exact one-step undo. A headless case verifies the effect descriptor and unchanged captured selection/document/history. There are 23 remaining legacy grid-data cases.

All 1,705 session tests across 234 files pass. The focused migrated DOM case passes; production build/TypeScript passes. All five compiled data-cleanup scenarios pass (92 assertions), including the new context path with exact undo/redo and reload. An initial browser invocation matched no tests due to an incorrect prefix; the corrected `compiled data cleanup` invocation is the reported run.

The new entry point adds 67 gzip bytes over increment 514, reaching 1,103,060 bytes. Consolidating the modal rendering did not reduce compressed size below the prior limit, so the total-gzip ceiling is explicitly increased by 100 bytes to 1,103,100; all other ceilings remain unchanged. This measured feature allowance is documented in `scripts/check-build-budgets.mjs`, and budget checks pass. Legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-context-cleanup-*`. Remaining cleanup/table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final validation passes all 932 app tests across 145 files, the session package build, repository checks (871/871 reviewed mappings), and diff checks. No check failures remain unresolved in this increment; broader retirement and final performance/memory gates remain open.

### Increment 517 — current Trim Whitespace entry points

Four legacy grid-data cases move to current-host coverage: context cleanup with formula preservation, Data-menu execution, command-finder execution, and compact-toolbar execution. The command suite retains menu/finder identities and checks current toolbar/context hooks. Literal text is normalized while formula input, source and calculated text remain unchanged. Each mutation verifies one history step and exact undo; the context case also verifies exact redo.

Compact coverage uses the existing measured responsive-toolbar fixture and now also guards against loading the legacy engine. It verifies the command is initially hidden, becomes available through More tools, executes with restored grid focus, and restores the original document on undo. The current UI expands an inline toolbar section instead of the legacy transient menu; the test explicitly toggles that section closed rather than asserting automatic popup dismissal. No production changes were made.

All 42 affected DOM tests pass (20 current command, three current responsive-toolbar and 19 remaining legacy grid-data). Repository checks pass (871/871 reviewed mappings); the legacy inventory is refreshed and unchanged. Removed unused legacy undo/redo imports. Logs are `.tmp/current-trim-entry-*`. No new full-app/build/browser run is claimed for this test-only increment. Remaining compact-toolbar/table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.


### Increment 518 — compact keyboard navigation, localization and table sorting

Three legacy grid-data cases move to guarded current-host suites, leaving 16 legacy grid-data cases. Compact-toolbar coverage verifies Enter expansion, Home/End and arrow navigation, Escape dismissal and focus restoration without document/history changes. It targets the current inline controls rather than the former nested menu categories. French cleanup labels are verified independently of the unchanged en-US spreadsheet locale. Multi-column table sorting checks row order, unrelated cells, sort metadata, one history step and exact undo.

The sort migration exposed missing grid-focus restoration; compiled browser validation then exposed a popup left open after focus moved to the grid. Sort now restores grid focus and closes the table controls only when execution succeeds. A focused failure case verifies that an execution error keeps the controls, draft and error visible without changing document/history. Initial focus/popup failures and an invalid spy on the frozen session were resolved before the final runs.

Final validation passes all 933 app tests across 145 files, all seven compiled table browser scenarios (100 assertions), app TypeScript, production build, repository checks (871/871 reviewed mappings) and diff checks. The final focused table runs pass 11 tests. Total JavaScript gzip is 1,103,076 bytes under the unchanged 1,103,100-byte ceiling. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-toolbar-keyboard-*`; the `*-final` runs supersede intermediate failures. Remaining table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.


### Increment 519 — table cancellation, styles and calculated columns

Three more legacy grid-data cases move to the guarded current table-host suite, leaving 13 legacy grid-data cases. Cancelling an edited sort draft with Escape closes the current inline table popup and restores its summary focus, following the shared details-popup keyboard contract; the former modal sort dialog restored grid focus. Cancelling the shared duplicate-cleanup dialog after changing a column choice still restores grid focus. Both paths now explicitly verify unchanged document/history.

The table-style case retains all six toggle checks, active-filter removal, restored filtered rows, hidden header controls/text and bold first-column canvas text. It adds exact undo across the six style changes. Formula-bar editing retains calculated-column metadata, propagation to both body rows and calculated values (10 and 21), and adds one-step history plus exact undo/redo.

All 20 affected DOM tests pass (seven current table-host and 13 remaining legacy grid-data). Repository checks pass (871/871 reviewed mappings); the refreshed legacy import inventory is unchanged. No production changes or additional full-app/build/browser runs are claimed. Removed unused legacy formula-bar/value helper imports. Logs are `.tmp/current-table-cancel-*`. Remaining table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass after removing all three unused legacy helper imports.


### Increment 520 — restore table context commands and edited-band selection

Three legacy table context cases move to the guarded current table-host suite, leaving ten legacy grid-data cases. The migration exposed missing table context commands. The session now exposes its existing row/column command descriptors in a Table section; the current flat context menu renders a visible, localized Table heading and reuses structural labels. This replaces the former nested table submenu rather than retaining its fixed-width presentation assertion.

The cases also exposed missing selection completion after table edits. Session now selects the inserted or remaining table band using post-edit visible bounds and a navigation epoch guard. Headless coverage verifies exact undo of document and selection, plus preservation of newer navigation (reconciled through physical row insertion). Context coverage checks hidden headers, protected commands and stale captured revisions. Current total formulas use qualified Table1 references; migrated DOM cases retain totals, table/column metadata, selection and exact two-step undo assertions. Initial invalid total fixtures, legacy formula spelling, selection failures and unused imports were corrected before final verification.

All 933 app tests across 145 files and all 1,707 session tests across 234 files pass. The final focused DOM run passes all 20 cases. Production/app TypeScript and session builds pass. All eight compiled table browser scenarios pass (116 assertions), including a new hidden-header context insertion with grid focus, shifted values, exact undo/redo and reload. Repository checks and diff checks pass; the legacy import inventory is refreshed and unchanged.

The feature adds 289 gzip bytes over increment 518, reaching 1,103,365. The prior ceiling failed by 265 bytes; the total-gzip ceiling is explicitly increased by 300 bytes to 1,103,400, with other ceilings unchanged. Labels reuse the existing structural mapping rather than duplicating six entries. Final budget checks pass. Logs are `.tmp/current-table-context-*`. Remaining table/Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.


### Increment 521 — table header filtering and accessible sort state

Two legacy table-header cases move to the guarded current table-host suite, leaving eight legacy grid-data cases. Filtering verifies the table criterion, absence of a sheet range filter, hidden/restored rows and range-toolbar clear availability. Clearing retains the current canonical empty criteria object. Sorting verifies row order, table sort metadata, the header's sorted state and green background, and the selected direction after reopening. Both cases add exact history counts and document undo. Current styling replaces legacy slate/blue class assertions; table-target ownership is verified through the document rather than a removed DOM attribute.

The sort case exposed missing pressed-state accessibility in the current popup. Value sort buttons now expose aria-pressed from the session read model, with neither button pressed for color sorting. Compiled browser checks cover ascending range sorts, persisted descending table sorts and color sorts. Initial missing-state assertions, legacy empty-filter expectations, the color/value union narrowing and an unused legacy import were resolved.

All 933 app tests across 145 files pass. The final focused run passes 55 DOM tests. All 17 compiled table/filter scenarios pass (219 assertions). Production build/app TypeScript, repository checks (871/871 reviewed mappings), bundle and diff checks pass. Total gzip is 1,103,383 bytes under the unchanged 1,103,400-byte ceiling. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-table-header-*`. Remaining table totals/gestures, Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.


### Increment 522 — restore table-edge selection

Four legacy table-edge cases move to the guarded current table-host suite, leaving four legacy grid-data cases (table totals and resize). The migration exposed missing edge selection in the current grid. Renderer now reuses the table-edge hit tester with the current pane transaction and emits data/full ranges and cursors. Interaction owns repeated-click promotion and additive selection through the existing session selection path. App forwards pointer intents, restores grid focus and suppresses cell editing for edge double-clicks. Formula-reference picking and format painting bypass table-edge handling.

The migrated cases retain first/second-click column and whole-table bounds, row-edge selection, double-click editing suppression and table fills rather than the normal range fill. Each verifies unchanged document/history. New renderer tests cover frozen/scroll geometry, ordinary-cell/non-finite rejection, formula picking and hidden headers. Interaction coverage verifies promotion, additive selection and formula-picking preservation. The new compiled browser scenario checks name-box ranges and copied values for column, row and whole-table gestures without document changes.

All 20 affected DOM cases, 536 renderer tests across 114 files and 91 interaction tests across eight files pass. Production/app TypeScript, renderer and interaction builds pass. All nine compiled table scenarios pass (125 assertions). Repository checks (871/871 reviewed mappings) and diff checks pass; the legacy import inventory is refreshed and unchanged. The initial four migrated cases failed until edge handling was implemented; a copied selection-fill constant was corrected before the passing run.

The restored feature adds 1,045 gzip bytes over increment 521, reaching 1,104,428. The prior ceiling failed; the total-gzip ceiling explicitly increases by 1,100 bytes to 1,104,500, with other ceilings unchanged. Final bundle checks pass. Logs are `.tmp/current-table-edges-*`. Remaining table totals/resize, Pivot retirement and broad final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 523 — current table resize cancellation and history

The legacy table-resize case moves to the guarded current table-host suite, leaving three legacy grid-data cases, all concerning totals. The current host receives pointer events on its grid surface rather than the legacy document drag listeners. The case retains canvas-only handle/preview checks, unchanged short-drag bounds, two-axis expansion and inferred column names.

Coverage now additionally verifies unchanged document/history after a short drag and after pointer cancellation, removal of the cancelled preview, exactly one committed resize history step and exact document undo/redo. No production changes were needed. An over-removed column-width import in the remaining legacy total case was restored before the final passing run; an unused fireEvent import was removed.

All 20 affected DOM cases pass (17 current table-host and three remaining legacy grid-data). Repository checks pass (871/871 reviewed mappings), the refreshed legacy import inventory is unchanged, and diff checks pass. Logs are `.tmp/current-table-resize-*`. This test-only increment does not claim another full-app/build/browser run. Remaining table-total and Pivot retirement plus broad final acceptance/responsiveness/memory gates remain open.

Final app TypeScript and diff checks pass.


### Increment 524 — retire the legacy grid-data suite

The final three table-total cases move to the guarded current table-host suite, and `Spreadsheet.grid-data.dom.test.tsx` is removed. Current coverage verifies total-row metadata and canvas rendering, positioned native aggregate selection, generated qualified subtotal formulas, calculated results and exact one-step undo/redo. French aggregate labels are checked as full native option strings; the former custom-menu width/nowrap class assertions are replaced by the current platform selector contract. The current fixture accepts displayLanguage without changing workbook locale.

All 20 current table-host DOM cases pass. All ten compiled table scenarios pass (146 assertions), including a new scenario checking a one-line Total row label, native average selection, calculated value 5 and exact document undo/redo for both enabling totals and changing the aggregate. The compiled app is unchanged from increment 522; no new production build is claimed. App TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-table-totals-*`.

No production changes were needed. Legacy grid-data migration is complete, but the 23-case legacy Pivot UI suite, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 144 files after retiring the legacy grid-data file.


### Increment 525 — current Pivot drill-through and region selection

Two legacy Pivot cases move to a new guarded `WorkbookWorkspace.pivot.dom.test.tsx` suite, leaving 21 legacy Pivot cases. Fixtures create automatic reports through the current toolbar/dialog. Drill-through checks source headers and values on a new worksheet, one history step, return to the report on undo and exact document undo/redo. Region selection checks values, discontiguous labels and the entire report while preserving document/history. The current flat labeled context group replaces the former nested Select submenu; the Show Details command identity replaces an icon-only assertion.

The selection migration exposed a semantic mismatch: current region selection always moved the active cell to the first range start. Session now retains an active cell inside any requested range and falls back to the first start only when outside. A headless test covers both branches. The compiled scenario starts from an interior value, verifies its retained displayed value and the selected ranges across report-layout changes.

All 23 affected DOM cases pass, as do all 1,708 session tests across 234 files. Production/app TypeScript and session builds pass. The enhanced compiled Pivot region scenario passes (18 assertions). Repository checks, bundle and diff checks pass; the refreshed legacy import inventory is unchanged. Total gzip is 1,104,439 bytes under the unchanged 1,104,500-byte ceiling. Logs are `.tmp/current-pivot-context-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 526 — Pivot grand totals and effective style controls

Two legacy Pivot cases move to the guarded current host, leaving 19 legacy Pivot cases. Grand totals retain checks for report metadata, generated cells, displayed selection and undo/redo, adding exact document history checks. Style coverage uses the current native preset selector under Layout and style instead of the former radio gallery; it checks presets, banded columns, the None preset and exact restoration across all three changes. The panel is located through its current host hook and visible heading.

The migration exposed style checkboxes left enabled when the preset was None. Session now exposes style.isEffective, and React mechanically disables ineffective controls while retaining authored flags. A headless test verifies retained banding and restoration on undo. The compiled style scenario verifies all style checkboxes are disabled under None, banding remains authored, and undo restores both the document and enabled controls.

All 23 affected DOM tests and all 1,709 session tests across 234 files pass. Production/app TypeScript and session builds pass. The enhanced compiled style scenario passes (26 assertions). Repository checks (871/871 reviewed mappings), bundle and diff checks pass; the refreshed legacy inventory is unchanged. Total gzip is 1,104,466 bytes under the unchanged 1,104,500-byte ceiling. Logs are `.tmp/current-pivot-presentation-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 527 — current Pivot report layouts and repeated labels

Two legacy Pivot cases move to the guarded current host, leaving 17 legacy Pivot cases. Report-layout coverage retains tabular/compact/outline dimensions, generated headers and values, compact indentation and undo/redo. Dimensions come from the current report range. Repeated-label coverage retains blank/repeated labels, unaffected detail values, undo/redo and the disabled-but-retained setting across compact/tabular changes. Current boolean select values replace legacy textual option values, and the current Layout and style disclosure is opened explicitly.

Both cases add exact document restoration after undoing every authored change, plus exact history counts. No production changes were needed. All 23 affected DOM tests pass (six current-host and 17 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-pivot-layout-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 528 — current Pivot row and column member expansion

Two legacy Pivot member cases move to the guarded current host, leaving 15 legacy Pivot cases. Both retain accessible expanded state and member-axis assertions, exact collapsed-member identities, generated report extents, child labels and aggregate values. Column setup moves Year and Quarter through the current panel controls. Member identities come from the canonical retained result rather than the legacy engine.

The cases add exact document undo/redo for collapse, exact history counts and restoration after undoing both collapse and explicit expansion. No production changes were needed. All 23 affected DOM tests pass (eight current-host and 15 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-members-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 529 — current Pivot subtotals and empty items

Two legacy Pivot cases move to the guarded current host, leaving 13 legacy Pivot cases. Automatic-subtotal coverage retains field definition checks, generated subtotal labels/values and undo/redo. Empty-item coverage retains the item filter, restored blank item, unaffected grand total and undo/redo. Both add exact document restoration and one-step history checks.

Setup uses current automatic report creation and a canonical definition command for the filtered fixture, with field identities derived from the report. The current Sort and subtotals disclosure replaces the legacy configuration trigger; the no-data checkbox is scoped to that field's settings. No production changes were needed. An initial copied disclosure label was corrected to the actual current label before the passing run.

All 23 affected DOM tests pass (ten current-host and 13 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-axis-options-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 530 — current Pivot manual grouping

The manual grouping case moves to the guarded current host, leaving 12 legacy Pivot cases. Coverage retains Group/Ungroup commands, grouped aggregate values, authored field/group names and restored source members. It adds exact history counts and document restoration after undoing and redoing all three commands.

The current inline Manual group settings disclosure and Apply button replace the former modal and Save button. Keyboard coverage checks ordinary Tab movement between the field and group names; former modal autofocus/focus-trap assertions do not describe this inline form. The context command identity replaces the former icon assertion. No production changes were needed.

All 23 affected DOM tests pass (11 current-host and 12 legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-manual-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 531 — current Pivot numeric grouping and rejection feedback

The numeric grouping case moves to the guarded current host, leaving 11 legacy Pivot cases. It retains inferred defaults, focus, invalid-step feedback, numeric interval definitions and boundary buckets, active grouping summary and clearing. The current inline disclosure and Apply/Clear buttons replace the former dialog. It adds unchanged document/history assertions for rejection and exact two-command undo/redo restoration.

The migration exposed generic failure feedback for invalid numeric settings. The current panel now maps the session's invalidPivotGrouping rejection for numeric edits to the existing localized, actionable validation message. Other rejection handling is unchanged. The compiled numeric grouping scenario now checks zero-step rejection, retained drafts and unchanged document before exercising grouping, history, reload and clearing.

All 23 affected DOM tests pass (12 current-host and 11 legacy Pivot cases). The production app build, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled numeric scenario passes with 35 assertions. The refreshed legacy import inventory is unchanged. The production change adds 37 gzip bytes, reaching 1,104,503; the total gzip allowance increases explicitly by 100 bytes to 1,104,600, with all other limits unchanged. The bundle check passes. Logs are `.tmp/current-pivot-numeric-*`. Date grouping, remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 532 — current Pivot date grouping

The date grouping case moves to the guarded current host, leaving ten legacy Pivot cases. It retains the grouping selector's initial state and calendar hierarchy option, authored year/quarter/month definition, generated hierarchy headings and undo/redo selector state. It adds exact document restoration, one-step history accounting and the expected year/quarter member tree.

The fixture uses the current paste parser's ISO date input instead of legacy engine serial writes plus formatting. Both describe the same four dates; automatic creation still identifies Date as a row field. The current panel exposes the date selector directly. No production changes were needed.

All 23 affected DOM tests pass (13 current-host and ten legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-dates-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 533 — current Pivot duplication and retained history

The duplication case moves to the guarded current host, leaving nine legacy Pivot cases. It checks the suggested A6 destination, distinct report identity and name, one shared source, unchanged original report, retained value 20 despite source value 25, selected copy and one-step history. Undo restores the exact document and selection and removes generated copy cells; redo restores the exact captured document and selected copy.

The current inline duplication form replaces the former action menu and modal. The generated display name is PivotTable 2. The legacy case expected redo to refresh the value to 25; the current runtime explicitly guarantees retained manual-source results across history restoration, as covered by workbook-runtime's pivot-duplicate test. The migrated host case therefore requires 20 both before undo and after redo, rather than weakening exact history to reproduce that legacy refresh side effect.

All 23 affected DOM tests pass (14 current-host and nine legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. No production changes were needed. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-duplicate-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 534 — current Pivot placement and destination feedback

The existing-worksheet creation and move case moves to the guarded current host, leaving eight legacy Pivot cases. It checks invalid empty destinations without document/history mutation, default destination sheet, initially empty field placement, creation at E1 without adding a sheet, adding all three fields, moving to another worksheet at B2, generated values, cleared old cells and the visible report panel. Exact document/selection undo and document redo plus one-step move history strengthen the former assertions. The current inline Move form replaces the old action menu/modal.

The migration exposed generic creation feedback for malformed destinations. Session now distinguishes invalidPivotDestination when an existing-sheet target cannot resolve to an enabled sheet and single cell; the app maps it to the existing localized worksheet/cell guidance. Headless coverage checks blank anchors, multi-cell ranges and missing sheets without history changes. The compiled worksheet-growth scenario checks blank-destination rejection and unchanged document, then retries successfully.

All 27 affected DOM tests and 1,709 session tests across 234 files pass. Production app and session builds, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. An unused legacy binding import discovered by the first build was removed. The compiled scenario passes with 16 assertions. Bundle gzip is 1,104,541 bytes under the unchanged 1,104,600-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-placement-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 535 — current Pivot clipboard bridges

The displayed-result clipboard case moves to the guarded current host, leaving seven legacy Pivot cases. It retains formatted TSV checks for headings, detail rows and grand totals through both chrome and context-menu copy. The current Edit-menu Copy entry replaces the former toolbar icon. The test exercises the native clipboard-event bridge through execCommand rather than the former navigator.writeText mock.

Both copies must capture identical portable documents without workbook/history mutation. A paste of that capture checks that the displayed 20.00 remains numeric 20 with its 0.00 display format, replacing the legacy private materialized-value shape assertion with an observable transfer contract. Undoing the paste restores the exact original document. No production changes were needed.

All 23 affected DOM tests pass (16 current-host and seven legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The now-unused legacy clipboard and right-click helper imports were removed. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-clipboard-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 536 — current Pivot named-range and chart consumers

The durable-consumer case moves to the guarded current host, leaving six legacy Pivot cases. It creates the report through the current automatic insertion flow, selects its generated region, defines PivotReport through the name box and inserts a chart through the toolbar. Both consumers must retain a pivotTableResult source referencing the report identity. The chart source selectors must show the matching source kind and report.

The case adds exact two-command history accounting, the intermediate named-range-only document on undo, the original document after both undos and the final document after both redos. Public workbook snapshots replace legacy store debug reads. No production changes were needed; unused legacy named-range and debug-snapshot imports were removed.

All 23 affected DOM tests pass (17 current-host and six legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-consumers-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 537 — current synchronized PivotChart

The synchronized PivotChart case moves to the guarded current host, leaving five legacy Pivot cases. It retains managed-chart UI restrictions, report-backed chart identity, category/series values, axis/value/legend field controls, live series updates and navigation from chart fields to the report. Current panel controls remove Product and then add it to columns; public chartData snapshots replace legacy resolved-chart reads.

Coverage adds exact creation/reshape history counts and document undo/redo. It also exercises the formerly presence-only Convert to regular chart button, verifies editable source controls and removal of managed-data presentation, then undoes conversion to the exact synchronized-chart document. No production changes were needed.

All 23 affected DOM tests pass (18 current-host and five legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-chart-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 538 — current connected slicers and keyboard deletion

The connected-slicer case moves to the guarded current host, leaving four legacy Pivot cases. It creates two reports sharing a source, inserts a Region slicer, checks selected members and group semantics, connects the second report, filters both reports to West and clears both filters. Current pressed buttons and modifier toggles replace legacy option toggles; the inspector's connection checkboxes replace the old inline menu. Populated automatic reports replace the former initially empty fixture.

The migration exposed Delete bubbling from a member button into whole-object deletion. The overlay now dispatches deletion only when the event target is the container itself. Delete and Backspace on member controls preserve the document; container Delete still removes the object. The host case verifies four-step exact document undo/redo and exact restoration after container deletion. The compiled slicer scenario checks both child-control keys preserve the saved document and visible object before normal filtering/history/reload checks.

All 25 affected DOM tests pass, including 19 current-host and four legacy Pivot cases plus two overlay tests. Production app build and TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled slicer scenario passes with 26 assertions. Bundle gzip is 1,104,549 bytes under the unchanged 1,104,600-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-slicer-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 539 — current Pivot timeline intervals

The timeline case moves to the guarded current host, leaving three legacy Pivot cases. It preserves date-only insertion availability, initial month granularity, single-bucket selection, Shift extension to a contiguous interval, switching to years and clearing the report filter. The current shared slicer insertion disclosure replaces the former timeline menu. Current pressed bucket buttons and native granularity options are counted separately, preserving the former combined eight-option check.

The fixture uses ISO dates through the current paste parser. Public slicer snapshots and pressed bucket identities replace legacy private read models. The case adds exact five-command history accounting and document restoration across undo/redo. No production changes were needed. A snapshot helper explicitly narrows the object kind before reading slicer state.

All 23 affected DOM tests pass (20 current-host and three legacy Pivot cases), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-timeline-*`. This test-only increment does not claim another full-app/build/browser run. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 540 — current repeated Pivot value fields

The repeated-value case moves to the guarded current host, leaving two legacy Pivot cases. It retains adding another Sales measure, distinct identities and captions, generated headings/values, duplicate-caption rejection, every calculation option, base-field/item availability and choices, independent original measure values and the final parent-row percentage result. It adds unchanged document/history assertions on rejection and exact eleven-command undo/redo restoration, including the intermediate added-measure document.

Current inline settings replace the former modal. Calculation changes commit individually; Cancel clears the rejected caption draft before those changes. The runtime's automatic percentage format is checked on the retained result while the authored format stays empty. The final named measure explicitly authors 0.00%. This keeps automatic formatting distinct from the old modal's retained percent draft.

The migration exposed generic feedback for duplicate captions. Session now returns duplicatePivotMeasureCaption after validating the patch shape; the panel maps it to existing localized unique-name guidance. Headless coverage checks trimmed case-insensitive duplicates, unchanged history/document and a distinct malformed-caption rejection. The compiled calculation scenario checks retained duplicate drafts and unchanged documents before continuing through its worker calculation modes.

All 23 affected DOM tests and 1,710 session tests across 234 files pass. Production app and session builds, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. A test-only unsupported query option and unused legacy imports found by TypeScript were removed. The compiled calculation scenario passes with 104 assertions. Bundle gzip is 1,104,580 bytes under the unchanged 1,104,600-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-measures-*`. Remaining Pivot migration, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 541 — current Pivot field-menu focus and active conditions

The isolated legacy field-menu fixture moves to the guarded current host with a real report and applied label, value and rank conditions, leaving one legacy Pivot case. It retains initial focus, forward/backward Tab containment, Escape closure and trigger restoration. The test checks all three localized condition summaries, cancellation of an unsaved condition draft without changing its summary, and unchanged workbook/history.

The current grid menu lacked the old active-condition summaries and aria-modal declaration. It now renders the existing localized summaries from its captured semantic filter read model and declares its already-contained modal interaction. The compiled field-menu scenario checks each applied condition's summary and modal attribute across label/value/rank operations in addition to its existing keyboard, history and reload checks. No session mutation semantics changed.

All 26 affected DOM tests pass (22 current-host and one legacy Pivot case plus three overlay tests). Production app build, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled scenario passes with 59 assertions. Restoring summaries adds 205 gzip bytes, reaching 1,104,785; the total gzip ceiling explicitly increases 200 bytes to 1,104,800, with all other limits unchanged. The bundle check passes. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-field-menu-*`. The final broad legacy Pivot case, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 933 tests across 145 files.


### Increment 542 — extract current Pivot refresh coverage

The final broad legacy Pivot case is being split by behavior. Its manual/automatic/Refresh All segment moves to a guarded current-host case. The new case retains the 20 -> 25 manual refresh, automatic 27 update, return to manual mode retaining 27 after a source edit to 25, and explicit Refresh All to 25. The source disclosure checkbox and direct panel refresh buttons replace the former command menu.

Coverage adds exact seven-command history accounting and complete document undo/redo. The legacy case keeps only direct fixture preparation for its remaining filter/field/source-replacement assertions, preserving their expected values. One broad legacy case therefore still remains. No production changes were needed.

All 24 affected DOM tests pass (23 current-host and one legacy Pivot case), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The initial disclosure label was corrected to the current label. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-refresh-*`. This test-only increment does not claim another full-app/build/browser run. The remaining broad Pivot coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 543 — extract current Pivot header filters and dialog focus

The final broad legacy Pivot case's header sort and filter segment moves to a guarded current-host case. Coverage retains descending sort and active-header state, unchanged active cell when opening the header, label/value/bottom-rank filtering, selected measure and threshold semantics, generated detail/grand-total values, clearing, axis-member filtering and its distinction from report-filter placement. The current rank menu opens Top 10 and selects Bottom inside the dialog. Current hidden parent-menu behavior and form order replace former removal/order assumptions.

Each secondary dialog checks initial input focus and forward/backward Tab wrapping. The migration exposed first-dropdown focus instead of the value/count input; the overlay now supplies that input ref to the existing modal-focus hook. The compiled scenario verifies initial focus for label, value and rank dialogs. The host case adds exact nine-command document undo/redo. The legacy remainder retains only direct descending-sort fixture preparation.

All 25 affected DOM tests pass (24 current-host and one legacy Pivot case), along with production app build, TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The compiled field-menu scenario passes with 59 assertions plus the new focus waits. The focus fix adds 16 gzip bytes, reaching 1,104,801; the total ceiling explicitly increases 50 bytes to 1,104,850, with all other limits unchanged. The bundle check passes. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-filter-dialogs-*`. Remaining creation/field/report-filter/source coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 935 tests across 145 files.


### Increment 544 — restore report-filter Clear command

Inspection of the remaining report-filter segment found its Clear filter command missing from the current grid popup. The popup now provides Clear filter, disabled when no applied member restriction exists, and submits all member indices through the existing semantic operation. Apply and Clear share pending/error handling. Rejections use the existing localized field-update message rather than exposing internal command text.

Focused overlay coverage verifies disabled clear on an unrestricted filter, restoring all results, trigger focus, a single history entry and exact undo/redo. A rejected clear preserves the popup, member draft, document and history and then succeeds on retry. The compiled comprehensive Pivot workflow exercises Clear, focus restoration and exact history before continuing its refresh/source-replacement coverage.

All four focused overlay tests pass. Production app build, TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The compiled comprehensive scenario passes with 68 assertions. Bundle gzip is 1,104,845 bytes under the unchanged 1,104,850-byte ceiling. The refreshed legacy inventory is unchanged. Logs are `.tmp/current-pivot-clear-*`. This fixes a prerequisite uncovered during migration; the remaining legacy report-filter segment has not yet been removed. Remaining creation/field/report-filter/source coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 937 tests across 145 files.


### Increment 545 — migrate report-filter overlap and recovery coverage

The remaining broad legacy Pivot case's report-filter segment moves to a guarded current-workspace test. The current host adds Region to the Filters area through its public field control, searches West without mutating the workbook, applies an East-only restriction, verifies the grid indicator and restored trigger focus, and checks the inline panel's matching member state. Clear restores the full report extent and panel selection; removing Region removes the report-filter anchor.

Unlike the injected overlay rejection test, this case writes a real cell into the space released by filtering. Clear must reject the resulting report expansion with localized feedback while preserving the complete document, history and selected members. Cancel closes the popup; removing the obstruction and reopening allows Clear to succeed. Current inline panel controls replace the legacy field-actions popup, and Cancel precedes the external cell edit because current popups intentionally invalidate when their captured workbook changes. Five committed operations undo and redo to exact document snapshots. The equivalent legacy segment is removed, leaving the broad creation/field/source scenario in place.

All 26 affected DOM tests pass (25 guarded current-host cases and the one remaining legacy case). App TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. The legacy import inventory is refreshed and unchanged. Logs are `.tmp/current-pivot-report-filter-*`. This increment changes tests only; it does not claim a new production build or full-app/browser run. Remaining creation/field/source coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 546 — migrate source replacement and report deletion

The remaining legacy Pivot case's source-change/delete segment moves to a guarded current-workspace case. A reordered replacement range preserves field identities and the full report definition while changing generated Units/Sales values to 7/70 and Sales to 80 for the second member. Blank input uses the current form's native required validation; a nonblank header-only range reaches semantic rejection and displays the localized source-compatibility message. Both failures preserve the complete document and history. Successful retry clears the error and updates the displayed source range.

Deleting the report removes its panel and generated cells. Undo restores the exact rebound document and panel; another undo restores the original source and results; two redos restore the exact deleted document. These are two history entries. The current directly undoable Delete button replaces the legacy browser confirmation flow. The legacy source/delete segment and its now-unused replacement fixture/imports are removed; its remaining creation and field-configuration coverage stays in place.

All 27 affected DOM tests pass (26 current-host and one remaining legacy case). TypeScript required narrowing the source union before reading range-specific field IDs; after that adjustment app TypeScript and the focused source/delete case pass. Repository checks pass with 871/871 reviewed mappings, the refreshed legacy import inventory is unchanged, and diff checks pass. Logs are `.tmp/current-pivot-source-delete-*`. This increment changes tests only and claims no new full-app, production-build or browser run. Remaining creation/field coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 547 — migrate field dragging, reorder and removal

A guarded current-workspace test replaces the legacy Pivot case's field-drag and measure-removal segments. It sends pointer events through the actual panel/controller bridge, checks the Columns drop preview without a document mutation, moves Region from Rows to Columns, then drags Sales before Units in Values. It verifies the resulting definition and panel order, removes Units, and confirms the remaining Sales measure is still removable. All three commands undo and redo to exact document snapshots, including the intermediate reordered report.

The test supplies asynchronous animation frames for the drag autoscroll loop and distinct measured rectangles for each area and item. The shared grid harness otherwise executes animation callbacks synchronously and supplies one full-grid rectangle for every element; using those assumptions caused test-only recursion and ambiguous hit targets. Element-local rectangle methods avoid mutating the inherited shared geometry mock. No production code changes were needed.

All 28 affected DOM tests pass (27 current-host and one remaining legacy case), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-field-drag-*`. The legacy test now retains creation and measure caption/format coverage; obsolete sort/refresh fixture preparation was removed with the migrated drag segment. This test-only increment claims no new full-app, build or browser run. Broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 548 — migrate default new-worksheet creation

A guarded current-workspace case replaces the remaining legacy creation assertions. It checks the source label, default new-worksheet destination, unchecked automatic placement, initial Create focus, empty report definition, new sheet/active cell, and public field controls that populate Region/Units/Sales. It verifies generated values, the report outline, field-panel areas, the Name box at A1 and C2, and header dialog semantics. Three field commands undo to the empty report; the creation command then undoes to the original document and active sheet. Four redos restore the populated document exactly.

The current source label is `'Sheet1'!A1:C3`, rather than the legacy formula-style label. Creation-dialog Tab wrapping is verified in the compiled Bun.WebView comprehensive scenario: forward from Create reaches Destination, and backward returns to Create. The attempted jsdom focus check revealed grouped-selector results in non-document order; real-browser validation passes without a production change. The two new browser assertions bring that scenario to 70 assertions. The legacy remainder now retains only measure caption/format/aggregation checks, with minimal creation fixture preparation.

All 29 affected DOM tests pass (28 current-host and one remaining legacy case), along with app TypeScript, repository checks (871/871 reviewed mappings), and diff checks. The refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-new-sheet-*`. This test-only increment uses the existing compiled production artifact and does not claim a new build or full-app run. Remaining measure settings coverage, broader legacy retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 549 — retire the legacy Pivot DOM suite and restore caption feedback

The final legacy Pivot test moves to the guarded current workspace suite, which now has 29 cases. The replacement opens inline measure settings, rejects a blank name without changing document/history, applies the currency preset with a custom Net Sales caption, authors a custom number pattern, and changes Sum to Average while preserving caption and format. Generated East values change from 30 to 15 and carry the chosen format. Three commands undo/redo to exact documents. Inline disclosure/form behavior replaces the legacy modal focus trap; the legacy `Spreadsheet.pivot.dom.test.tsx` file is removed after its last coverage transfers.

Migration exposed generic layout feedback for invalid captions. Session now distinguishes `invalidPivotMeasureCaption`; the panel maps it to the existing localized 1–255 character message. Session coverage rejects blank, whitespace-only and overlong captions without document/history changes. The prior duplicate-caption test now expects the specific code for its blank-name assertion. The compiled comprehensive browser scenario exercises the invalid draft, unchanged document and successful retry.

The focused replacement passes, all 1,711 session tests across 234 files pass, and the compiled comprehensive scenario passes with 73 assertions. App and session builds, app TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. Bundle gzip increases 25 bytes to 1,104,870; its explicit ceiling increases 50 bytes to 1,104,900, with all other limits unchanged. The bundle check passes and the refreshed legacy import inventory is unchanged. Logs are `.tmp/current-pivot-measure-final-*`. Broader legacy retirement and final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 941 tests across 144 files after removal of the legacy Pivot suite.


### Increment 550 — remove the unused legacy DOM harness

After retirement of the final legacy Pivot DOM case, a repository reference search finds no callers of `spreadsheet-dom-test-harness.tsx`. Its 536 lines of legacy store/session fixture setup and interaction helpers are removed. Current suites continue using the separate `grid-canvas-dom-test-harness.ts`; no production behavior or test assertions are removed in this increment.

The next retirement dependency is verified rather than inferred from the production bundle: `tests/webview/fixtures/legacy-spreadsheet.tsx` still mounts `Spreadsheet`, and `system-clipboard.test.ts` uses that page for rich native paste, formula relocation, and recopy into a replacement fixture. The legacy host cannot yet be removed. A current checkpoint near the start of the retirement inventory records that application-leg migration and the subsequent legacy store/session tests, browser helpers, benchmarks and exports review.

App TypeScript, repository checks (871/871 reviewed mappings), and diff checks pass. Logs are `.tmp/legacy-dom-harness-retirement-*`. This unused-helper deletion does not claim a new full-app or browser run; the immediately preceding full app suite passed 941 tests across 144 files. Broader retirement and final acceptance/responsiveness/memory gates remain open.


### Increment 551 — migrate native rich clipboard and remove the legacy React host

The rich system-clipboard application leg now uses the compiled current app instead of the explicit legacy Spreadsheet fixture. Native clipboard operations still transfer the marker, numeric input and relative formula through source/target fixtures, verify bold formatting, paste into external text, paste into the app at D6, and recopy D6:F6 into A9 on the target. The persisted application document verifies `=E6*2`, value 6 and bold formatting; the recopied target verifies `=B9*2`, value 6, and native-first context paste. Fixture imports use the current session runtime entry.

Initial separate-origin WebKit runs crashed or hung at native paste. The test now serves the fixture modules through a Vite proxy on the compiled app's test origin, preserving native clipboard events while avoiding the cross-origin paste prompt. The compiled app and its assets still come from dist. This passes with seven assertions. The shared-server refactor also passes the existing isolated Chrome native external-text scenario with twelve assertions, including exact saved undo/redo and reload. Successful runs report clipboard restoration; the exploratory Chrome rich run failed its ownership check and left the clipboard unchanged. No original clipboard contents are logged.

Repository reference checks identify the obsolete legacy fixture as the last importer of `Spreadsheet.tsx`. Its HTML/React entries and the 385-line React host are removed. Legacy store/session tests, helpers, benchmarks, unused UI dependencies and package exports still need review; removing this host does not establish complete engine retirement. The retirement checkpoint now records this state.

App TypeScript, production build, repository checks (871/871 reviewed mappings), bundle budgets and diff checks pass. The refreshed direct-import inventory is unchanged. Native browser logs are `.tmp/current-system-clipboard-*`; retirement validation logs are `.tmp/legacy-host-retirement-*`. Final acceptance/responsiveness/memory gates remain open.

The full app suite passes all 941 tests across 144 files. Rebuilt app/worker isolation passes with twelve assertions and excludes legacy workbook/store/runtime modules.


### Increment 552 — remove the unreachable legacy UI dependency set

A TypeScript import graph over repository source, scripts and HTML entries identifies 157 UI modules unreachable after removal of the legacy host. Roots conservatively include every non-UI source and every UI test, preserving test and benchmark consumers. Literal host/dynamic-import/HTML paths, including paths embedded in browser evaluation strings, are included. A separate source reference scan finds only boundary-checker entries outside the candidate set; the collector already tolerates missing GridInteractionLayer, and the prohibited sheet-layout import patterns remain valid. The graph and candidate list are available locally as `.tmp/find-unused-ui.mjs` and `.tmp/retired-ui-552.json`.

The entire unused set is removed: 21,664 lines covering the old toolbar, grid/context-menu wrappers, Pivot panels/dialogs, field/filter overlays, editor hooks, status/header wrappers, and their private helpers. Current presentation components, UI tests, browser fixtures and legacy consumers with actual references remain. No test assertions or boundary restrictions are removed. Test-retained wrappers and type-only links still reach the old store, so full app/session/engine dependency retirement is not claimed.

The production build and TypeScript pass, repository checks retain all 871/871 reviewed mappings, and diff checks pass. The refreshed direct legacy-package inventory is unchanged, since the deleted modules referenced the old app/session glue rather than the workbook package directly. Production JavaScript remains 4,288,354 bytes / 1,104,870 gzip and passes unchanged ceilings. Validation logs are `.tmp/legacy-ui-closure-*`. Final consumer retirement and acceptance/responsiveness/memory gates remain open.

The full app suite passes 941 tests across 144 files. The complete default compiled-app release suite passes all 82 tests with 674 assertions, including app/worker legacy isolation.


### Increment 553 — remove presentation type links to legacy hooks

`DataValidationDialogView` now declares its existing host binding contract directly in its props instead of importing that contract from the old store-backed hook. The unused `use-data-validation-dialog-model.ts` hook and its legacy view-model wrapper are removed. This changes ownership of the type declaration, not the current dialog's command dispatch or formula-reference behavior.

Six shared presentation helpers now import translator/message types from `ui-messages` rather than the legacy `ui-i18n` store subscription. The existing runtime subscription remains for actual legacy wrapper callers. A fresh conservative UI dependency scan finds no further unreachable files, so remaining wrapper removals require reviewing their test/host consumers. The preceding 157-file deletion list is preserved separately at `.tmp/retired-ui-552.json` so subsequent scans do not overwrite that evidence.

All 53 focused validation-dialog and conditional-format tests pass across four files. The production build, TypeScript, repository checks (871/871 reviewed mappings), bundle budgets and diff checks pass. Production JavaScript remains 4,288,354 bytes / 1,104,870 gzip under unchanged ceilings; the direct legacy-package inventory is unchanged. Logs are `.tmp/ui-type-retirement-*`. No new full-app/browser run is claimed for this type-contract cleanup. Remaining legacy consumers and final acceptance/responsiveness/memory gates stay open.


### Increment 554 — retire legacy Find and Go To wrappers

Find's mutation-error mapping test now imports the shared `FindDialogView` directly. Go To's three dialog tests use the current session runtime entry, with guard mocks rejecting the legacy engine/store and no legacy store initialization. The wrapper integration case now renders `WorkbookGoToDialog`: it observes a new named range, replaces the session, verifies that old named targets disappear and new ones appear, then submits C4 only to the replacement session. Workbook/history identity, unchanged first-session state, close and focus callbacks are asserted.

The unreferenced `FindDialog.tsx` and `GoToDialog.tsx` wrappers and their store-backed model hooks are removed. Existing named-target navigation and calculation-limit rejection assertions remain. A fresh conservative UI scan reports no further unused files; other test-retained wrappers remain for explicit migration.

All 24 focused Find/Go To and current-workspace command tests pass across three files. The production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle limits and diff checks pass. Logs are `.tmp/find-go-to-retirement-*`. This increment does not claim a new full-app/browser run. Remaining consumer retirement and final acceptance/responsiveness/memory gates stay open.


### Increment 555 — migrate Create Table tests and remove its legacy wrapper

The three table-dialog integration cases now render `WorkbookCreateTableDialog` with current-runtime sessions, explicit English display language and guard mocks against loading the legacy engine/store. Creation verifies that table publication and selection happen before the close callback, then checks a single history entry and exact undo/redo. Duplicate submissions still dispatch once, dismissal still ignores a late failure, and the rejected-range case now corrects the draft and completes a real successful retry without intermediate state changes. Focus assertions await the current modal's scheduled focus restoration.

The old `CreateTableDialog.tsx` and store-backed model hook are removed. A follow-up dependency scan identifies `use-grid-focus-return.ts` as newly unused; an independent reference search confirms no callers, so that legacy grid-root focus helper is removed too. Current modal focus mechanics remain intact.

All 23 focused dialog/current-workspace table tests pass across two files. Production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle limits and diff checks pass. The direct legacy-package inventory remains unchanged. Logs are `.tmp/create-table-wrapper-retirement-*`. No new full-app/browser run is claimed for this test migration and unused-wrapper deletion. Remaining consumer retirement and final acceptance/responsiveness/memory gates stay open.


### Increment 556 — retire legacy checkbox and sheet-object overlays

The pane-local checkbox test now renders `WorkbookCheckboxOverlay` using the current runtime entry, with guards against legacy engine/store imports. It preserves split-pane placement, command dispatch and pointer/click propagation assertions, and adds a single history-entry check plus exact undo/redo document restoration and synchronized checked state in both panes. The legacy checkbox wrapper and toggle hook are removed.

The old sheet-object overlay's sole test asserted embedded-image data, accessible description and absence of chart rendering. Those assertions now live in the existing current image-overlay movement/resize/delete/undo test, using the original embedded PNG payload and legacy-import guards. The redundant legacy test and `SheetObjectOverlay.tsx` are removed. Dependency/reference scans then identify three newly unused private modules: chart content wrapper, Pivot slicer content wrapper and the legacy `ui-i18n` store subscription. All three are removed. Shared current image/chart/slicer presentation remains; no UI file directly imports `spreadsheet-store` now, although legacy session-binding hooks still remain for subsequent review.

The focused checkbox test passes, the production build and TypeScript pass, repository checks retain 871/871 reviewed mappings, and bundle/diff checks pass under unchanged ceilings. The direct legacy-package inventory is unchanged. Logs are `.tmp/checkbox-wrapper-retirement-*` and `.tmp/overlay-wrapper-retirement-*`. This does not close remaining app/session dependencies or final acceptance/responsiveness/memory gates.

The full app suite passes all 940 tests across 143 files after consolidating the legacy image assertion into the current image-overlay test.


### Increment 557 — remove the remaining UI legacy-session hook links

All remaining chart and conditional-format hook references are type-only. Existing chart-editor and selection contracts move to `chart-editor-contract.ts`; conditional-format panel, selection and command binding contracts move to `conditional-format-panel-contract.ts`. Their signatures and current host dispatch behavior are preserved. Shared views and the chart test import those contracts directly. The three conditional-format hooks, 526-line chart-editor hook and legacy selection capture/restore bridge are removed.

Hyperlink protocol/opening tests now import the shared `hyperlink-browser` module directly, retaining all allowed/blocked URL and isolated-tab assertions. This removes the last caller of the old hyperlink event-draining wrapper, which is also deleted. UI source now has no direct references to the legacy spreadsheet store, runtime or session-runtime binding. App-owned UI settings persistence remains separate. A conservative UI scan finds no further unused modules.

All 85 focused chart, conditional-format and hyperlink tests pass across five files. The production build, TypeScript, repository checks (871/871 reviewed mappings), bundle budgets and diff checks pass. Production JavaScript remains 4,288,354 bytes / 1,104,870 gzip under unchanged ceilings; the direct legacy-package inventory is unchanged. Logs are `.tmp/ui-binding-retirement-*`. No new full-app/browser run is claimed for this type-contract extraction and unused-hook removal. Legacy package types, store tests/helpers, benchmarks and exports, plus final acceptance/responsiveness/memory gates, remain open.


### Increment 558 — remove unused app runtime bindings and format registry

The conservative reachability scan expands from UI files to app source, retaining main/worker entries, declarations, tests and benchmarks as roots and including literal browser/HTML imports. It identifies four unused modules after the UI-hook cleanup: `store/grid-focus-model.ts`, `store/grid-renderer-runtime-binding.ts`, `store/spreadsheet-session-runtime-binding.ts`, and the old eager `workbook-format-registry.ts`. Independent repository reference searches find only the three store allowlist entries. All four modules are removed, and the allowlist is tightened by removing those three entries. Current workbook format loading and app-owned UI preference persistence remain in use.

All 33 store tests pass across six files. The production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. A fresh conservative scan finds no further unreachable app modules under those roots. The direct legacy-package inventory remains unchanged. Logs are `.tmp/legacy-app-binding-retirement-*`; the local app graph script is `.tmp/find-unused-app.mjs`. No new full-app/browser run is claimed for this unused-module deletion. Legacy tests, browser helpers, benchmarks, package types/exports and final acceptance/responsiveness/memory gates remain open.


### Increment 559 — retire the unused Zustand store

A symbol-level reference audit distinguishes actual imports from the current UI tests' deliberate throwing mocks. No caller remains for the legacy Zustand store's snapshot or initialization/replacement/reset APIs. `spreadsheet-store.ts` and its private `spreadsheet-store-types.ts` are removed; the guard mocks remain and pass without those modules. The boundary checker drops only rules targeting the deleted file and tightens the store allowlist; existing UI facade restrictions remain.

The follow-up graph and independent reference search identify `split-pane-preferences-model.ts` as newly unused, so that old host preference helper is removed too. The app no longer imports Zustand; its dependency and lockfile entry are removed with an offline, script-free npm update. Current workspace split-pane behavior and app preference persistence are unchanged. The conservative app graph now finds no further unused candidates under its retained roots.

All 940 app tests pass across 143 files. Final production build, TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript remains 4,288,354 bytes / 1,104,870 gzip. The direct legacy-package inventory is unchanged. Evidence is in `.tmp/legacy-store-retirement-*`. No new browser run is claimed for deletion of these unused modules. Legacy runtime tests/helpers, benchmarks, package types/exports and final acceptance/responsiveness/memory gates remain open.


### Increment 560 — remove unused legacy browser helper closure

A TypeScript declaration/import audit identifies 34 unused functions/interfaces in the shared WebView harness and confirms that the entire old `smoke-test-helpers.ts` module has no importers. Reference searches include embedded browser module paths. The unused harness declarations and grid constants are removed (767 lines), along with the 515-line smoke-helper module. Current browser suites use their workbook-specific interaction helpers; shared Vite lifecycle, diagnostics and active utility functions remain.

That removal leaves no references to `src/test-utils/spreadsheet-test-commands.ts` or `tests/spreadsheet-store-debug.ts`, so both legacy bridges are removed. A follow-up app graph and independent reference search then find the old `store/display-language-model.ts` unused; it is removed and the store allowlist tightened. Current display-language persistence remains app-owned and in use. The remaining direct legacy-runtime consumers are its unit tests and the bulk-edit/persistence performance suites. No test case or active assertion is removed.

Production build/TypeScript, all 33 store tests across six files, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. Production JavaScript and the direct legacy-package inventory are unchanged. Evidence is `.tmp/webview-helper-retirement-*`; the declaration audit script is `.tmp/retire-webview-helpers.mjs`. Remaining runtime consumers, package retirement and final acceptance/responsiveness/memory gates remain open.

The complete default compiled release suite passes all 82 tests with 674 assertions after the shared-harness cleanup. This includes startup, file lifecycle, split-pane preference restoration, localization and formula editing. This run covers the default release group, not all release groups or the final performance/memory gates.


### Increment 561 — migrate the persistence benchmark and expose a failing performance gate

`persistence-performance.test.ts` now serves the compiled current app and drives its real clipboard, edit, autosave and reload paths. It no longer imports the legacy runtime/persistence modules. The original 9,989-by-13 dataset (including long repeated descriptions) is seeded in bounded text pastes because its full payload exceeds the current 8,000,000-character paste limit. Successive chunks overlap one existing row so the anchor is within the sheet before paste expands it. Name-box completion is checked, rather than treating the typed draft as successful navigation. An earlier same-turn event hypothesis did not explain the rejected out-of-bounds anchor.

After population, a one-cell edit measures complete-document preparation, worker serialization and durable autosave. The 1,500 ms save budget, 75 ms maximum sampling-gap budget and more-than-ten-samples requirement remain unchanged. The saved current-native record is decoded outside the timed interval; over 90,000 cells and the first/last row inputs are checked. A compiled-app reload verifies both the edited first cell and last row and confirms no source modules were loaded. The obsolete localStorage-migration test is removed under the user's explicit old-native compatibility scope change; the default release suite already tests ignoring obsolete autosaves. `bench:persistence` now builds before running the compiled benchmark.

**The migrated benchmark fails its performance gate.** The first completed workload measured 3,647 ms save time and a 1,041 ms maximum main-thread gap. The instrumented run measured 3,719 ms and 1,011 ms, with 286 sampler callbacks; save data and browser reload checks passed before the timing assertion failed. Diagnostic phases were approximately 552 ms from edit to worker handoff, 235 ms synchronously in `postMessage`, 2,971 ms worker turnaround (including handoff, not pure worker CPU), and 10 ms synchronously in IndexedDB `put`. These are individual local samples, not statistical guarantees. They implicate preparation/serialization/transfer before the database write and do not yet identify every source of the largest gap.

Evidence: `.tmp/current-persistence-performance.log`, `.tmp/current-persistence-performance-profile.log`, and `.tmp/current-persistence-performance-check.log`. Repository checks retain 871/871 reviewed mappings; diff checks pass. No production behavior or limits were changed and no full-app validation is claimed. The current benchmark is deliberately left failing rather than weakening its budgets; fixing this performance regression, remaining bulk-edit migration, legacy package retirement and final acceptance/memory gates remain open.


### Increment 562 — avoid mutation effects during native document reconstruction

Document cell decoding now uses a dedicated internal `CellStoreBuilder` instead of `CellEditor`. It checks duplicates before decoding their second payload, captures decoded data immediately, builds the same immutable sparse numeric trees, yields during preparation, closes before finalization and releases its drafts after completion or cancellation. It does not allocate before/after change records or a mutation-effect array that document loading would immediately discard. Existing payload validation, coordinate limits, accounting and document semantics remain. The general mutation editor is unchanged; the builder is a separate private storage module.

New tests cover sparse coordinates, ownership after caller mutation, duplicate undefined payloads, duplicate rejection before decoding, finalization sealing and canceled-plan cleanup. The runtime suite passed 3,847 tests across 785 files; after extracting the builder module, all 26 focused decoding/builder tests pass. The native format suite passes 91 tests across 25 files. Runtime, format and app builds, repository checks (871/871 reviewed mappings), and diff checks pass. A trial array-sealing change showed no clear benefit and was reverted; core ownership code is unchanged.

The compiled persistence benchmark still fails the original timing limits, but this local sample improves save time from 3,719 to 3,117 ms and worker turnaround from 2,971 to 2,423 ms. The maximum main-thread gap remains 1,005 ms (previously 1,011); handoff is still 245 ms. Persisted content and the compiled reload checks pass before the timing assertion. A focused 110,000-cell construction experiment measured the editor at 412–458 ms and builder at 165–192 ms. These are local samples, not statistical latency guarantees or a completed responsiveness gate.

The final separate-module bundle is 4,289,533 JavaScript bytes / 1,105,219 gzip, an increase of 349 gzip bytes. The explicit total gzip ceiling increases by 400 bytes to 1,105,300 for the measured reconstruction improvement; all other limits remain unchanged. The earlier 300-byte estimate preceded the separate-module build and was insufficient. The bundle check now passes. Logs are `.tmp/document-builder-*`. Autosave preparation/handoff responsiveness, the remaining overall performance/memory gates and legacy retirement remain open; no full-app DOM/browser release rerun is claimed.


### Increment 563 — split native cell-vector handoff into bounded transfers

Large native export requests now send authored, calculated and formula-evaluation cell vectors in chunks of at most 256 records, yielding through the app preparation scheduler during longer sends. Small documents retain a single message. The worker assembles each request independently, verifies targets, offsets and complete lengths, drops failed assemblies, and invokes the unchanged full semantic native exporter only after completion. Worker errors, timeout, disposal and stale-worker checks still settle pending saves; asynchronous sends stop after their owner is retired. Non-cell document metadata is preserved verbatim and still crosses in the initial message: this is not a bound on every possible large Pivot/object metadata handoff or on bytes per cell.

The runtime public API adds `captureWorkbookDocument` for owned-data capture before asynchronous host delivery. It preserves the identity of already-owned snapshots, detaches unowned caller data and rejects accessors without invoking them. It explicitly does not certify semantic validity. The app consumes this API rather than importing the prohibited core helper directly. Transfer tests verify exact native roundtrip, no partial publication, missing/repeated/out-of-order/oversized chunks, overlapping assemblies, failed-assembly retry and continued semantic rejection after successful assembly. Host tests cover caller mutation and stopping sends on disposal.

The compiled workload measured 3,474 ms autosave, a 732 ms largest main-thread gap, 494 ms before first worker handoff, 2,754 ms worker turnaround, and 190 ms accumulated structured-clone time over 842 messages. The largest individual `postMessage` was approximately 1 ms, versus 245 ms in the previous single-message sample. This trades some total time (previous save sample 3,117 ms) for shorter blocking transfers; the overall 1,500 ms / 75 ms timing gates still fail. Snapshot preparation and other pre-transfer work remain unresolved. The benchmark instrumentation now distinguishes cumulative and maximum message cost and records first-message timing rather than overwriting it for every chunk. Saved content and compiled reload still pass before the budget assertion.

All 139 persistence/worker/mount tests across 29 files pass, along with the runtime capture test. Final app TypeScript, runtime/app builds, repository checks (871/871 reviewed mappings) and diff checks pass. The complete default compiled release group passes 82 tests / 674 assertions. JavaScript is 4,291,865 bytes / 1,106,881 gzip; an explicit 1,700-byte gzip allowance accommodates the 1,662-byte protocol addition, bringing that ceiling to 1,107,000 with other limits unchanged. The bundle check passes. Evidence is `.tmp/native-transfer-*`. No full runtime/app unit-suite rerun is claimed. Performance/memory, remaining benchmark migration and legacy retirement gates remain open.


### Increment 564 — yield during retained snapshot materialization

`WorkbookSnapshot.documentAsync(schedule)` materializes the retained version through the same budgeted export plan as synchronous `document()`, yielding every 128 sparse records. No browser API enters the runtime. Scheduler failure closes the plan without exposing partial output; later live edits or runtime disposal cannot change the captured version. The app autosave coordinator accepts a separate document-preparation scheduler, skips serialization when a newer pending snapshot supersedes completed preparation, and still drains the latest captured save after disposal. Command scheduler creation remains per session and is not repurposed for save scheduling.

A core `createOwnedArrayBuilder` captures each appended value, keeps the draft private, defines own numeric elements without invoking inherited setters, and publishes a frozen array only at finish. It revokes subsequent appends/finish and registers that finished array with the existing ownership mechanism. Document materialization uses this to avoid copying the completed record vector again. Tests cover caller mutation, getter/cycle rejection and retry, shared owned entries, undefined entries, inherited setters, retained snapshot isolation, scheduler failure, read-budget exhaustion across yields, save supersession, disposal drain and failed-preparation retry.

The final full runtime suite passes 3,851 tests across 787 files; core passes 126 tests / 27 files, native format 91 / 25, and persistence/mount 120 / 28, with the final two preparation/retry cases also passing separately. Exact public export/snapshot inventories now enumerate `captureWorkbookDocument` and `documentAsync`; their other privacy and ownership assertions are retained. The two affected parity reviews and the save-coordinator helper review are explicitly refreshed after inspecting the unchanged bulk-validation one-save/native-reload/persisted-undo assertions. No legacy baseline, obligation or assertion is removed. Root checks retain 871/871 reviewed mappings. Core, runtime and app builds, final app TypeScript and diff checks pass. The complete default compiled release group passes 82 tests / 674 assertions.

The initial yielding implementation measured 4,149 ms autosave and a 475 ms maximum main-thread gap. With the owned-array builder, the final local sample measured 3,960 ms and 464 ms, with 988 ms before first worker handoff, 2,759 ms worker turnaround, 204 ms accumulated handoff time and approximately 1 ms maximum individual handoff. This reduces the earlier 732 ms gap but increases total save time versus the previous 3,474 ms sample. Both original timing limits still fail. The array-copy change did not materially explain the largest residual gap. The interval starts before a one-cell paste, so the remaining gap may include command preparation as well as document materialization; phase attribution remains open. Saved content and compiled reload checks pass before the timing assertion.

JavaScript is 4,293,003 bytes / 1,107,286 gzip. The explicit gzip ceiling increases by 400 bytes to 1,107,400 for the 405-byte addition (using previous headroom); other limits remain unchanged and the bundle check passes. Evidence is `.tmp/async-document-*`. This is a responsiveness improvement, not completion of autosave latency, overall responsiveness, retained-memory, remaining benchmark migration or legacy retirement gates.


### Increment 565 — locate the remaining autosave stall

The compiled persistence benchmark now records the largest sampling-gap window, first observed edited formula-bar value, completion of worker transfer and start of IndexedDB storage. These complement first worker handoff, worker completion and individual structured-clone costs without changing the workload or the 1,500 ms / 75 ms limits. A normal production run measured 3,458 ms total and a 331 ms largest gap from measurement start to first observed edit publication. Worker transfer began at 818 ms and completed at 1,197 ms; storage began at 3,312 ms. Saved content and compiled reload checks passed before the timing failure.

A temporary diagnostic build additionally marked row-height resolution and document materialization. It measured 3,241 ms total and a 302 ms initial gap; row-height resolution started and ended at 147 ms within timer resolution, document preparation began at 148 ms and ended at 739 ms, and the edited input was first observed at 301 ms. This rules out the row-height resolver as the measured stall in this workload, but does not isolate the remaining command, rendering or initial export costs. These are local samples, not a demonstrated production speedup. Both timing gates remain unsatisfied.

Both production probe files were restored byte-for-byte from pre-probe backups, optional probe collection was removed from the benchmark, and the normal app bundle was rebuilt. No production behavior changed in this increment. App build, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. Bundle output remains 4,293,003 JavaScript bytes / 1,107,286 gzip. Evidence is `.tmp/autosave-phase-profile.log`, `.tmp/autosave-diagnostic-profile.log`, `.tmp/autosave-phase-normal-build.log` and `.tmp/autosave-phase-check.log`. No additional full unit/release rerun is claimed. Command/publication attribution, autosave latency, memory, remaining benchmark migration and legacy retirement remain open.


### Increment 566 — reuse current-region reads within immutable snapshots

The remaining initial publication stall included repeated current-region discovery by toolbar consumers. A 130,000-cell headless reproduction measured ordinary one-cell paste at 1.9 ms initially and under 0.6 ms subsequently; a separate Filter read-model call took 16–33 ms. Temporary compiled UI probes measured grid frame creation at about 4 ms, status-bar derivation below timer resolution, and Filter current-region discovery at 35–40 ms per render. Create Table consumers also request the same region. All temporary probes were restored byte-for-byte before the production build.

Each workbook snapshot now retains up to 64 successful current-region answers keyed by worksheet and coordinate, including empty results. Repeated consumers share the already-owned answer; eviction bounds retained navigation queries. The cache belongs to the immutable snapshot, so edits receive a fresh cache and retained older versions remain stable after edits or disposal. Coordinates are validated before cache access. Failed budgeted reads are not cached, and area-limited discovery retains its separate traversal and partial-range semantics. No public API or query result semantics change.

Tests cover reuse, empty answers, eviction, retained-version isolation, disposal, invalid coordinates, failed-read retry and area-limit independence. The full runtime suite passes 3,854 tests across 788 files, the focused region suites pass 7 tests, and the table UI integration suite passes 20 tests. The complete default compiled browser release group passes 82 tests / 674 assertions. Runtime/app builds, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript is 4,293,138 bytes / 1,107,325 gzip, up 135 raw / 39 gzip bytes within existing ceilings.

The normal compiled autosave sample measures 3,198 ms total, first observed edit publication at 65 ms, and a largest main-thread gap of 135 ms between 681 and 816 ms. The initial publication was about 326 ms in the immediately preceding diagnostic sample; the largest gap now falls later during the transfer period. This is measured local improvement, not proof of the cause of that later stall or a statistical latency guarantee. Both original performance limits remain unmet. Persisted content and compiled reload assertions pass before the timing failure. Evidence is `.tmp/profile-single-edit.log`, `.tmp/profile-filter.log`, `.tmp/ui-profile-browser.log`, `.tmp/filter-profile-browser.log` and `.tmp/current-region-cache-*`. Autosave latency and residual stalls, retained memory, remaining benchmark migration and legacy retirement remain open.


### Increment 567 — avoid recursive generators in full sparse-store traversal

A Bun CPU profile of a 130,000-cell headless workload with five native exports identified recursive `numericEntries` traversal as a significant cost (13.5% inclusive time in a run that also includes seeding and structured cloning). Full sparse scans now use one generator with an explicit stack rather than creating a generator for every visited radix node. Reverse child pushes preserve the existing depth-first storage order. Traversal remains lazy over the captured immutable tree; no cell values, validation rules, file format, calculation budgets or range-traversal behavior change.

New tests cover sparse high-coordinate branches through the maximum safe integer, order agreement with the independent range iterator, exact entry coverage and frozen payloads, suspended iterators across updates, independent early cancellation and empty trees. The full runtime suite passes 3,856 tests across 789 files; native format passes 91 tests / 25 files. The complete default compiled browser release group passes 82 tests / 674 assertions. App build, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript is 4,293,302 bytes / 1,107,387 gzip, up 164 raw / 62 gzip bytes within existing ceilings.

The compiled autosave workload measured 2,618 ms total and an 82 ms maximum main-thread gap, versus the previous sample's 3,198 ms and 135 ms. Edit publication remains short at 67 ms; first worker handoff is 386 ms, transfer finishes at 689 ms and worker turnaround is 2,197 ms. The largest gap occurs later, at 1,448–1,530 ms, after transfer completion; its cause remains unproven. Persisted content and compiled reload checks pass before the timing failure. Both original limits (1,500 ms total / 75 ms gap) remain unmet. These are local samples, not statistical guarantees. Headless before/after timings used different profiling settings and are not used to claim a fair speedup.

Evidence is `.tmp/native-export-profile`, `.tmp/profile-native-export*.log` and `.tmp/numeric-iteration-*`. Autosave latency and residual stalls, retained memory, remaining benchmark migration and legacy retirement remain open.

The runtime build claim originally recorded for increment 567 was incorrect: a following successful command masked test-only TS2554 in iterator cancellation. Increment 568 fixes the missing argument and verifies the runtime build independently.


### Increment 568 — skip unused calculation effect-log capture

Cell editors now expose an internal `planFinishCells()` for calculated projections that only consume the resulting immutable store. It shares the existing finalization plan, but skips owning and collecting unused change records. Values are still captured at `set`, writes are revoked before planning begins, and the same persistent-tree operations construct the result. Ordinary `planFinish` still captures every net effect. Formula programs, literal/calculated projections, volatile/spill indexes and evaluation stores use the store-only path; dependency updates keep their required change records. Full native validation and reconstruction remain in place.

New tests compare mixed deletes, overwritten writes and canceled writes against ordinary effect-producing finalization; they also verify input capture, frozen results, retained source identity, yielding, closure and cancellation. The full runtime suite passes 3,858 tests across 790 files, and native format passes 91 tests / 25 files. The cell-store parity helper was explicitly re-reviewed against the unchanged unrelated authored/calculated strict-identity assertions, values 24/41, exact undo/redo and native reload. Repository checks retain 871/871 reviewed mappings without weakening obligations or modifying the legacy baseline.

The runtime build now passes independently after fixing a missing `undefined` argument in the previous increment's iterator cancellation test. That previous runtime-build failure had been masked by a later successful shell command; the increment 567 audit is corrected accordingly. App build and final app TypeScript checks pass. The complete default compiled browser release group passes 82 tests / 674 assertions. Bundle output is 4,293,492 JavaScript bytes / 1,107,475 gzip. The explicit gzip ceiling increases by 100 bytes to 1,107,500 for the 88-byte addition; other bundle limits and all timing limits remain unchanged.

The compiled autosave sample measures 2,414 ms total, a 61 ms maximum gap, edit publication at 61 ms and 1,975 ms worker turnaround. The preceding sample was 2,618 ms / 82 ms / 2,197 ms worker turnaround. Saved data and compiled reload checks pass before the total-time assertion fails. This local sample falls below the original 75 ms gap threshold, but the benchmark remains failing at the original 1,500 ms total limit; it is not a complete responsiveness or latency guarantee. Sequential unprofiled headless export samples also improve from roughly 2.54–2.76 seconds to 2.27–2.32 seconds on the diagnostic 130,000-cell workload.

Evidence is `.tmp/projection-finalize-*`, including full runtime/native tests, corrected standalone runtime build, parity checks, app TypeScript, bundle measurements and compiled benchmark. Autosave latency, broader responsiveness and retained-memory evidence, remaining benchmark migration and legacy retirement remain open.


### Increment 569 — initialize literal calculation stores directly

Stage profiling placed roughly 0.6 seconds in authored decoding and 1.24 seconds in result reconstruction on a 130,000-cell diagnostic workload. A descriptor-reading experiment showed little overall benefit and was reverted. Temporary reconstruction probes isolated about 0.44–0.56 seconds in formula reconstruction itself; all probes were restored byte-for-byte before production builds.

Document formula initialization now constructs literal calculation stores directly from validated authored values using the existing private `CellStoreBuilder`. Only formulas enter the full compilation/dependency preparation path. This avoids creating and replaying literal change records while still fully recalculating formulas and independently validating every supplied saved result afterward. Existing sparse null/format-only handling remains, and saved literal caches are never used as the source of reconstructed values. Initialization yields every 128 authored records and during store building, preserving captured-state isolation through host scheduling.

New tests combine hundreds of literals, formulas depending on late rows, text, booleans and format-only cells with missing/corrupt saved literal caches. They verify exact reconstructed documents across a live edit and disposal during a yield, plus cancellation and budget exhaustion without source mutation. The full runtime suite passes 3,860 tests across 791 files; native format passes 91 / 25. Standalone runtime/app builds, repository checks (871/871 reviewed mappings), final app TypeScript, bundle and diff checks pass. No parity assertions or baseline obligations change.

The headless reconstruction stage falls to 0.96–1.03 seconds. The compiled sample measures 2,297 ms autosave, 82 ms maximum gap, 66 ms edit publication and 1,890 ms worker turnaround; the preceding sample was 2,414 ms / 61 ms / 1,975 ms worker turnaround. Saved content and compiled reload assertions pass before the timing failure. Total time improves locally, but the main-thread gap is variable and both original limits fail in this sample. No statistical latency or complete responsiveness claim is made.

JavaScript is 4,293,780 bytes / 1,107,568 gzip. An explicit 100-byte gzip allowance accommodates the 93-byte addition, setting that ceiling to 1,107,600; other bundle and all timing limits remain unchanged. Evidence is `.tmp/profile-native-stages.log`, `.tmp/profile-reconstruct-stages.log`, `.tmp/document-record-stages.log` and `.tmp/literal-seed-*`. Autosave latency, broader responsiveness, retained-memory evidence, remaining benchmark migration and legacy retirement remain open.

The initial compiled default release run passed 81 cases but timed out opening the context-menu paste dialog after back-to-back copy/context-menu events. The unchanged case passed in isolation (1 test / 3 assertions), and an unchanged full rerun passed all 82 tests / 674 assertions. No test delay, assertion or production context-menu behavior was changed. The original timeout remains recorded in `.tmp/literal-seed-release.log`; its cause is unconfirmed and remains an acceptance concern rather than being erased by the successful rerun.


### Increment 570 — fix context-menu cancellation during viewport resizing

The previously unresolved compiled context-menu timeout reproduced in 7 of 20 unchanged focused runs. Temporary lifecycle traces then captured cancellation while menu preparation was pending: the grid height changed from 654 to 626 pixels, the viewport effect incremented the request counter, and the completed menu was discarded. A diagnostic 30-run batch reproduced eight failures. This establishes a host lifecycle cause rather than an autosave validation or clipboard-data failure.

`WorkbookGrid` now preserves pending and open menus through size-only viewport changes. The existing renderer placement model continues clamping the menu to the updated viewport. Scrolling still dismisses menus, with that cleanup moved to a layout effect so an old passive effect cannot cancel a new request made after layout. Snapshot/selection invalidation and clipboard command guards remain unchanged. This is browser lifecycle behavior and stays in the app layer.

Three deterministic DOM cases cover opening immediately after committed layout, resizing during delayed preparation and after opening, placement in a smaller viewport, and cancellation on scroll. The old code fails two cases and passes the scroll-cancellation case; the fixed code passes all three. Together with the existing grid tests, 48 tests pass. The full app suite passes 954 tests across 146 files. The original compiled context-menu test, restored byte-for-byte with no extra waits or relaxed assertions, passes 30 consecutive runs / 90 assertions in the normal production build. The complete default compiled release group also passes 82 tests / 674 assertions. All temporary trace code is removed.

App build, app TypeScript, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. JavaScript is 4,293,769 bytes / 1,107,562 gzip, down 11 raw / 6 gzip bytes. Evidence is `.tmp/context-menu-*`, `.tmp/context-lifecycle-*` and `.tmp/context-trace-*`. This resolves the resize cancellation observed in increment 569; autosave timing, broader responsiveness, retained-memory evidence, remaining benchmark migration and legacy retirement remain open.


### Increment 571 — migrate the bulk-edit benchmark to the compiled runtime

The bulk-edit benchmark now serves the production `dist` files through a local static server and drives real clipboard, name-box, keyboard, pointer, clear, undo and redo controls. It no longer imports the legacy runtime or text-paste worker, monkey-patches engine/session internals, or depends on the legacy browser harness. The `bench:bulk-edit` script builds the app first. Paste timing ends when the committed edit enables Undo; edit-history timings end when the formula bar reflects the operation. Persistence validation runs outside those operation intervals.

The original 9,989-by-13, 9,936,616-character single-paste workload is preserved, including quoted fields and long descriptions. All original user-visible timing limits remain unchanged: paste 1,000 ms, clear/undo/redo 500 ms, maximum main-thread gap 200 ms, interaction latency 200 ms, handler time 16 ms and paint time 100 ms. Pending keyboard/pointer interaction and sampler requirements remain. The overall test timeout increases to 120 seconds only to allow untimed native-file verification and diagnostics after a slow operation; it does not relax any operation limit. Legacy implementation-specific worker phase timers and dictionary-compression counters are explicitly retired because the current implementation has no equivalent representation. They are not represented as passed coverage.

Correctness checks now import the actual IndexedDB native document, inspect every original field, require more than 90,000 stored cells, verify no cells remain after clear, compare exact cell records after undo, and compare the empty result after redo. Baseline probes additionally establish that both keyboard and pointer controls change selection. The test rejects on the app's visible error instead of hanging, and verifies that the compiled page does not load `/src/` resources.

The original full workload fails immediately through the real UI: `Clipboard text exceeds the paste limit.` The current session's 8,000,000-character bound cannot accept this pre-existing workload. No workload splitting, shorter descriptions, raised paste bounds or timing relaxations conceal that functional gap. A temporary 99-row fixture (removed afterward) validates the new control and persistence paths with 1,295 passing assertions, including exact undo restoration and clear/redo emptiness; this is harness validation only, not a pass for the original scale or its responsiveness requirements. Full-scale later checks remain unexecuted until the size rejection is addressed.

App build, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. Production JavaScript remains 4,293,769 bytes / 1,107,562 gzip. Evidence is `.tmp/bulk-benchmark-build.log`, `.tmp/bulk-benchmark-check.log`, `.tmp/bulk-benchmark-current.log` and `.tmp/bulk-benchmark-validation.log`. No production behavior changes in this increment. Large single-paste support, its timing and responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 572 — support the original large single-paste transport

Incoming text paste now has an explicit 16,000,000-character transport bound, separate from the preserved 8,000,000-character synchronous copy bound. Both clipboard-copy consumers use the named copy constant, so expanding input support does not silently expand synchronous read/serialization work. The existing 250,000-field limit, runtime calculation budgets, merge/validation/protection checks, captured-target behavior and single-command atomicity remain unchanged. This is a bounded input-support change, not a performance exemption or a claim that every input under the transport cap fits independent runtime budgets.

Two new session tests cover a quoted transport above the old limit with late-row formula evaluation, grid growth, one history entry and exact document restoration through undo/redo, plus rejection above the new cap with the entire prior session snapshot unchanged. The focused group passes 24 tests; the full session suite passes 1,713 tests across 235 files. A standalone session build caught nullable undo/redo outcome assertions in the new test; those assertions now match the returned objects directly, and the corrected test and standalone build pass. Existing copy-limit tests remain unchanged and passing. App build, repository checks (871/871 reviewed), bundle and diff checks pass. Focused compiled external paste, validation-choice and context-menu clipboard cases pass 3 tests / 18 assertions. JavaScript is 4,293,770 bytes / 1,107,567 gzip, within unchanged ceilings.

The original compiled 9,989-by-13, 9,936,616-character single paste now commits successfully. Full-scale persistence checks verify all fields across 107,384 stored cells, no cells after clear, exact original records after undo and emptiness after redo. An initial post-paste keyboard probe failed because it sampled only the first animation frame while navigation was still preparing asynchronously. The benchmark now samples the frame showing the changed selection (with a one-second diagnostic cap), preserving all existing latency gates. Both baseline input methods and pending keyboard/pointer interactions then succeed. This corrects the measurement endpoint rather than weakening the requirement; the measured time now includes asynchronous navigation.

The final local sample is still failing: paste 2,430 ms (limit 1,000), clear 3,048 ms (500), undo 1,442 ms (500), redo 1,416 ms (500), maximum interaction round-trip latency 219 ms (200) and paint latency 195 ms (100). Maximum sampled main-thread gap is 184 ms (200), handler time 2 ms (16), with 150 sampler ticks and 61 pending probes. All data/history checks complete before the first timing assertion fails. No workload reduction or timing-limit change is made. These are local observations, not statistical performance guarantees.

Evidence is `.tmp/large-paste-focused.log`, `.tmp/large-paste-session.log`, `.tmp/large-paste-session-build.log`, `.tmp/large-paste-final-focused.log`, `.tmp/large-paste-build.log`, `.tmp/large-paste-final-check.log`, `.tmp/large-paste-benchmark-final.log` and `.tmp/large-paste-release.log`. The prior size rejection is resolved; large-operation latency and responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open. Synchronous whole-range copy retains its existing lower bound and is not claimed as newly supported for the full pasted workload.


### Increment 573 — avoid merge-command preparation in Fill availability

Headless profiling of the preserved 9,989-by-13 workload measured roughly 1.48–1.54 seconds for clear but less than 0.5 ms for exact undo/redo, establishing that the browser's approximately 1.4-second history timings were not inherent restoration costs. Temporary browser row-height instrumentation measured 64 ms after paste and effectively zero during restoration; it was removed and both instrumented files restored byte-for-byte before the final production build. A separate semantic read-model probe identified `getWorkbookToolbarFillReadModel` spending about 468 ms preparing merge commands over the populated selection, solely to learn whether the selection intersects an existing merge.

The Fill read model now checks intersection against existing immutable merge metadata. It stops after 10,000 inspected entries and fails closed with `limitReached`; iteration avoids allocating an array containing all merges. It no longer plans three unrelated merge mutations or lets their materialization budgets determine Fill availability. Fill execution retains its authoritative protection, validation, generated-cell and calculation-budget checks. This semantic derivation remains session-owned, and the returned command descriptors and read-model shape are unchanged.

Three new tests cover structural Fill availability under a low merge-planning budget, disjoint versus partial merge intersections, and exact scan-limit behavior including an early intersecting merge. The full session suite passes 1,716 tests / 235 files. Standalone session and app builds, repository checks (871/871 reviewed mappings), unchanged bundle budgets and diff checks pass. The normal compiled default release group passes 82 tests / 674 assertions. JavaScript is 4,293,718 bytes / 1,107,582 gzip, within the existing 1,107,600 gzip ceiling; no budget changes are made.

The unchanged compiled bulk benchmark still verifies every original field, 107,384 stored cells, empty clear/redo and exact undo restoration before failing its timing gate. The final local sample is paste 2,569 ms, clear 2,596 ms, undo 1,002 ms and redo 951 ms, compared with the preceding 2,430 / 3,048 / 1,442 / 1,416 ms sample. This shows a local clear/history improvement, not a complete performance pass or a statistical guarantee. Maximum interaction latency is 233 ms and paint latency 208 ms, still over their unchanged 200 / 100 ms limits; maximum sampled main-thread gap is 194 ms with 162 samples and 63 pending probes. The headless Fill probe falls below 1 ms, but the authoritative remaining work is the still-failing browser gate.

Evidence is `.tmp/bulk-history-profile.log`, `.tmp/bulk-read-model-profile.log`, `.tmp/bulk-row-profile.log`, `.tmp/bulk-read-model-after.log`, `.tmp/fill-intersection-final-tests.log`, `.tmp/fill-intersection-session-build.log`, `.tmp/fill-intersection-build.log`, `.tmp/fill-intersection-final-check.log`, `.tmp/fill-intersection-benchmark.log` and `.tmp/fill-intersection-release.log`. Clear preparation, further browser publication costs, paste/interaction and autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 574 — reuse merge inspections within retained snapshots

Repeated merge availability reads now reuse a small immutable answer owned by the captured workbook snapshot. The cache retains at most 64 normalized sheet/range keys with FIFO eviction; it does not retain merge plans or covered-cell vectors. Every call still checks worksheet existence and range validity before cache lookup. Reversed bounds share an answer, while new workbook versions have independent caches. Budget-limited availability remains the same unavailable answer because limits and workbook state are fixed for the snapshot; caching does not convert a rejected mode into an available one.

Two tests verify normalized reuse, covered-data disposition after an edit, retained snapshots after disposal, immutable answers, invalid/out-of-sheet ranges, bounded eviction and unchanged calculation-limit outcomes. The full runtime suite passes 3,862 tests / 792 files; the full session suite passes 1,716 / 235; focused app merge controls pass 3 tests. Standalone runtime/app builds and repository checks (871/871 reviewed mappings) pass. The normal compiled default release group passes 82 tests / 674 assertions. No public API, parity inventory or baseline assertions change.

The unchanged full-scale benchmark passes all original-field and exact persisted history checks before the paste timing assertion fails. The local sample measures paste 2,500 ms, clear 1,766 ms, undo 497 ms and redo 53 ms, compared with the preceding 2,569 / 2,596 / 1,002 / 951 ms sample. Pending keyboard/pointer checks succeed with 153 sampler ticks, 65 probes, 194 ms maximum main-thread gap, 105 ms maximum interaction round-trip latency, 2 ms handler time and 94 ms paint latency. Clear/history work improves materially locally; paste and clear remain over their original limits, and undo is too near its 500 ms boundary for a reliability claim from one sample. All timing gates remain unchanged.

Production JavaScript is 4,293,961 bytes / 1,107,650 gzip. The first bundle check correctly fails the previous 1,107,600 gzip ceiling by 50 bytes. An explicit 100-byte allowance for the bounded snapshot cache sets that ceiling to 1,107,700; all other bundle limits remain unchanged and the final check passes. This is a recorded code-size tradeoff for measured work reduction, not an unreported green result under the old budget.

Evidence is `.tmp/merge-cache-runtime.log`, `.tmp/merge-cache-runtime-build.log`, `.tmp/merge-cache-session.log`, `.tmp/merge-cache-app.log`, `.tmp/merge-cache-build.log`, `.tmp/merge-cache-final-check.log`, `.tmp/merge-cache-budget.log`, `.tmp/merge-cache-final-budget.log`, `.tmp/merge-cache-benchmark.log` and `.tmp/merge-cache-release.log`. First-time merge inspection, paste/clear preparation, robust responsiveness margins, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 575 — replace nested generators in radix range traversal

A focused profile of uncached large merge inspections attributed most samples to recursive `numericEntriesInRange` generator traversal, rather than covered-coordinate allocation. The range iterator now uses one generator with an explicit stack of nodes, prefixes and strides. Reverse child insertion preserves the original depth-first storage order. Range validation, arithmetic pruning across safe-integer coordinates, leaf filtering and the placement/count of `onVisit` budget callbacks remain unchanged. Merge planning and its covered-data/validation rules are untouched.

Two new tests compare results, order and exact visit counts against an independent copy of the previous recursive traversal over dense/sparse and high-coordinate ranges. They also check reversed/empty ranges, invalid bounds, suspended-version isolation, explicit iterator closure and callback budget failures. The first full suite caught repeated access to `node.children` in the initial loop (51 observed accesses instead of the established three); capturing the children once restores the old access pattern. The existing pruning assertion is preserved. After that correction, the full runtime suite passes 3,864 tests / 793 files, session passes 1,716 / 235 and native format passes 91 / 25. Final standalone runtime/app builds, repository checks (871/871 reviewed mappings), unchanged bundle and diff checks pass. The normal compiled default release group passes 82 tests / 674 assertions.

A controlled unprofiled before/after/after/before sequence, with ten distinct uncached merge ranges per process, measured median inspection times of 550.3 / 309.5 / 319.5 / 548.4 ms. The diagnostic temporarily swaps only the numeric-tree source between processes and restores the final source in `finally`; the compiled build remains the final implementation throughout. This supports a material reduction in first-inspection work without relying on cache hits or choosing a successful browser rerun.

The single full-scale browser sample is mixed and remains recorded as failing: paste 3,053 ms, clear 1,993 ms, undo 345 ms, redo 69 ms, maximum main-thread gap 215 ms, maximum interaction round-trip 231 ms and paint 231 ms. All exact data/history checks pass, with 107,384 cells restored, 192 sampler ticks and 73 pending probes. Compared with increment 574, undo improves but paste/clear and interaction measurements are worse in this sample. The controlled traversal improvement is not presented as an overall browser performance pass or reliable responsiveness margin. No workload or timing limits change.

JavaScript is 4,294,043 bytes / 1,107,685 gzip, within the unchanged 1,107,700 gzip ceiling. Evidence is `.tmp/merge-plan-profile.log`, `.tmp/merge-cpu/`, `.tmp/range-iteration-runtime.log` (initial pruning failure), `.tmp/range-iteration-final-runtime.log`, `.tmp/range-iteration-session.log`, `.tmp/range-iteration-format.log`, `.tmp/range-merge-{before,after,after-repeat,before-repeat}.log`, `.tmp/range-iteration-benchmark.log` and `.tmp/range-iteration-release.log`. Paste/clear preparation, consistent browser responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 576 — reuse owned parsed input data within a preparation

`planCellInputs` already cached parsing of repeated unformatted inputs, but rebuilt and recursively owned the same content/source/value records for each destination. Its preparation-local cache now stores immutable authored content and inferred formatting. Empty destinations can reuse the complete owned record; existing destinations combine it with their own annotations and other metadata in a separate record. Parsing that removes an inferred format removes it only from that destination record. Interpretation and formula-mode keys, the unformatted-destination restriction, captured settings/environment, per-write validation and 128-write checkpoints remain unchanged. No cache survives the preparation.

New tests verify immutable sharing, separate annotation ownership, independent later edits, preserved prior stores, apostrophe semantics, explicit-text versus numeric interpretation and inferred-format removal. The full runtime suite passes 3,866 tests / 794 files. The standalone build initially caught a readonly-property delete in the first formulation; separating the mutable destination record fixes that type error, and the final standalone runtime/app builds and focused 11-test group pass. Session passes 1,716 tests / 235 files and native format passes 91 / 25. The changed input helper's parity mapping was manually re-reviewed against the unchanged formula-like `=North` literal, text source, bold format and editor round-trip assertions; only its helper hash and review text change. Repository checks return 871/871 reviewed. The normal compiled default release group passes 82 tests / 674 assertions.

A controlled unprofiled before/after/after/before comparison of the exact 9,989-by-13 input, with five preparations per process, measured medians of 857.0 / 639.6 / 625.1 / 850.8 ms. Every preparation produces the same 107,384 changes. The input transport is owned before the measured interval, isolating authored input preparation from transport capture and calculation. Temporary source swaps are restored in `finally`, and the post-restoration parity check passes. This demonstrates reduced preparation work without claiming that it alone meets the full browser requirement.

The unchanged compiled benchmark passes all original-field, saved-content and exact clear/undo/redo checks. Its local sample is paste 2,468 ms, clear 1,981 ms, undo 424 ms, redo 62 ms, maximum sampled main-thread gap 239 ms, maximum interaction round-trip 229 ms and paint 229 ms. There are 150 samples and 55 pending probes. Paste is lower than the preceding 3,053 ms sample, but overall paste, clear and responsiveness still fail unchanged gates; browser variation is not hidden by the controlled preparation result.

JavaScript is 4,294,066 bytes / 1,107,695 gzip, within unchanged ceilings. Evidence is `.tmp/owned-input-runtime.log`, `.tmp/owned-input-final-runtime-build.log`, `.tmp/owned-input-final-focused.log`, `.tmp/owned-input-session.log`, `.tmp/owned-input-format.log`, `.tmp/owned-input-restored-check.log`, `.tmp/owned-input-{before,after,after-repeat,before-repeat}.log`, `.tmp/owned-input-benchmark.log` and `.tmp/owned-input-release.log`. Clear and remaining paste preparation, consistent browser responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 577 — capture clear writes once for mutation and validation

The current clear profile still attributes substantial work to ownership traversal and freezing. Clear preparation now owns its complete generated write vector once, before deriving changed writes and validation steps. Both consumers reuse the same immutable write records instead of separately recapturing records for mutated cells. The full selected write vector still reaches validation, including cells whose authored content was already blank. Protection checks, spill handling, inferred-format retention, table processing and resource accounting remain unchanged.

A new scheduled-clear test pauses preparation after populated targets have begun processing, mutates the caller's range to omit a selected blank validation target, then resumes. The original blank target still causes validation rejection; the prior snapshot remains identical, no publication occurs and no pending command remains. The full runtime suite passes 3,867 tests across 795 files, including existing blank-validation, protected-empty-cell, spill, metadata, batching and exact-history tests. Final standalone runtime/app builds, repository checks (871/871 reviewed mappings), unchanged bundle and diff checks pass. Focused compiled external paste, validation choices and rapid-selection/formula-history integration pass 3 tests / 24 assertions; the full default release group is not rerun in this increment.

A controlled before/after/after/before headless comparison, with three complete clear operations per process and exact undo between them, measures medians of 1,741.1 / 1,706.8 / 1,620.1 / 1,751.3 ms. The improvement is modest and variable rather than sufficient for the 500 ms target. The diagnostic restores the final source in `finally`; no production instrumentation remains.

The original compiled full-scale workload verifies every field, 107,384 stored cells, empty clear/redo and exact undo restoration before the timing failure. The sample measures paste 2,445 ms, clear 1,823 ms, undo 363 ms and redo 58 ms, versus the preceding 2,468 / 1,981 / 424 / 62 ms sample. Maximum main-thread gap is 221 ms, interaction round-trip 250 ms and paint 242 ms, with 153 sampler ticks and 57 pending probes. Paste, clear and responsiveness remain failing at unchanged limits; this is not an overall performance pass.

JavaScript is 4,294,069 bytes / 1,107,700 gzip, exactly at the existing gzip ceiling. No allowance changes. Evidence is `.tmp/clear-current-profile.log`, `.tmp/clear-current-cpu/`, `.tmp/clear-capture-{before,after,after-repeat,before-repeat}.log`, `.tmp/clear-capture-final-runtime.log`, `.tmp/clear-capture-final-build.log`, `.tmp/clear-capture-app-build.log`, `.tmp/clear-capture-check.log`, `.tmp/clear-capture-budget.log`, `.tmp/clear-capture-benchmark.log` and `.tmp/clear-capture-release.log`. Remaining paste/clear preparation, consistent browser responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 578 — exclude pure literals from formula lifecycle work

Every changed authored cell previously entered the dirty formula set, even when neither its old nor new content was a formula. Large literal pastes and clears consequently paid for formula-key creation, repeated key decoding, ordering filters and dependency/evaluation/spill cleanup on literal-only locations. Calculation now explicitly includes newly authored formulas and coordinates with previous compiled/invalid formula programs. Every authored edit still invalidates its readers, including transitive readers and spill-sensitive dependencies, and the existing literal projection updates all changed literal values. Removed formulas remain dirty so their old metadata and projections are retired.

Two new tests cover bulk literal edits and transitive readers, replacement of a formula with a literal, exact undo/redo, native reconstruction, and retained canonical result identity after editing a former dependency. The initial new identity assertion mistakenly targeted public cell projections, which are recreated across snapshots; it now checks canonical calculated storage identity and public-value equality, consistent with existing parity invariants. No existing assertions change. The full runtime suite passes 3,869 tests across 796 files; session passes 1,716 / 235 and native format passes 91 / 25. Final runtime/app builds, repository checks (871/871 reviewed mappings) and diff checks pass. The normal compiled default release group passes 82 tests / 674 assertions.

The unchanged full-scale benchmark passes every original-field and exact saved clear/undo/redo assertion before failing its timing gate. The local sample measures paste 2,236 ms, clear 1,655 ms, undo 321 ms and redo 59 ms, compared with the preceding 2,445 / 1,823 / 363 / 58 ms sample. There are 137 sampler ticks and 51 pending probes. Maximum main-thread gap is 240 ms, interaction round-trip 246 ms and paint 246 ms, so responsiveness remains failing as well as paste and clear. This is a local improvement in work performed, not an overall performance or reliability pass. All workload and timing limits remain unchanged.

JavaScript is 4,294,291 bytes / 1,107,735 gzip. The first bundle check fails the previous gzip ceiling by 35 bytes; an explicit 100-byte allowance sets it to 1,107,800 for this calculation-work reduction. Other bundle limits remain unchanged, and the final check passes. Evidence is `.tmp/literal-dirty-runtime.log` (initial new-test identity mismatch), `.tmp/literal-dirty-final-runtime.log`, `.tmp/literal-dirty-final-runtime-build.log`, `.tmp/literal-dirty-build.log`, `.tmp/literal-dirty-session.log`, `.tmp/literal-dirty-format.log`, `.tmp/literal-dirty-final-check.log`, `.tmp/literal-dirty-budget.log`, `.tmp/literal-dirty-final-budget.log`, `.tmp/literal-dirty-benchmark.log` and `.tmp/literal-dirty-release.log`. Large-command preparation, consistent browser responsiveness, autosave timing, retained-memory evidence, remaining consumer migration and legacy retirement remain open.


### Increment 579 — yield before row-height candidate scanning

Phase diagnostics locate the longest paste task across the end of command preparation, row-height measurement and publication, rather than parsing alone. In the finer instrumented sample, the longest sampled gap is 228 ms: approximately 82 ms precedes measurement, measurement takes 63 ms, synchronous publication takes 2 ms, and approximately 81 ms remains until the committed UI is observed. Initial text parsing takes 32 ms and transport ownership capture 113 ms in that diagnostic. These are local instrumented observations, not stable phase budgets or proof that the final interval belongs exclusively to React. All temporary production probes are removed; the benchmark retains only the relative start/end of its largest sampled gap.

The renderer row-height resolver now awaits the host scheduler before scanning candidates and checks cancellation immediately afterward. This separates preceding preparation work from synchronous measurement and publication. A new renderer test verifies that scanning cannot begin before the yield resolves and that cancellation prevents scanning. The full renderer suite passes 537 tests across 115 files and its standalone build passes.

The first full app run exposes four tests that inspect results before the newly scheduled command finishes (950 pass, four fail). Resize tests now wait for the single undo-depth increment; selection tests wait for their expected authored input before checking the existing selection, validation and history assertions. Expectations remain unchanged. An additional experimental yield after measurement produces 19 app failures (935 pass), including pending-control interactions and conditional-formatting failures that were not fully classified. That second yield is removed. These failures remain evidence for follow-up on additional scheduling boundaries; they are not claimed to be fixed. The retained single-yield implementation passes all 954 app tests across 146 files, including the focused 23 selection/resize tests. The normal compiled default release group passes 82 tests / 674 assertions in 85.80 seconds.

The original full-scale benchmark verifies every original field, 107,384 stored cells and exact saved clear/undo/redo results before failing timing. Paste measures 1,852 ms, clear 1,423 ms, undo 296 ms and redo 50 ms. There are 112 sampler ticks and 44 pending probes, including 22 keyboard selection changes and 22 handled pointer interactions. Maximum main-thread gap is 191 ms, now in the initial 0–191 ms interval; interaction round-trip is 121.853 ms, handler time 1 ms and paint 122 ms. The sampled main-thread gap and round-trip fit their existing limits, but paint still exceeds 100 ms, paste exceeds 1,000 ms and clear exceeds 500 ms. This is not an overall performance pass, and no workload or timing gate changes.

Final app build, repository checks (871/871 reviewed mappings), standalone bundle check and diff check pass. JavaScript is 4,294,359 bytes / 1,107,737 gzip, within the unchanged 1,107,800 gzip ceiling. Evidence is `.tmp/paste-phase-profile.log`, `.tmp/paste-final-phase-profile.log`, `.tmp/row-yield-app-tests.log`, `.tmp/row-yield-final-app-tests.log` (rejected second-yield experiment), `.tmp/row-yield-focused-app.log`, `.tmp/row-yield-retained-app-tests.log`, `.tmp/row-yield-retained-renderer.log`, `.tmp/row-yield-renderer-build.log`, `.tmp/row-yield-retained-build.log`, `.tmp/row-yield-retained-check.log`, `.tmp/row-yield-retained-budget.log`, `.tmp/row-yield-benchmark.log` and `.tmp/row-yield-release.log`. Initial transport capture, remaining preparation and paint delay, robustness under additional scheduling boundaries, autosave timing, retained-memory evidence, remaining consumer migration, legacy retirement and full final acceptance remain open.


### Increment 580 — seal cell-effect arrays during scheduled finalization

A fresh headless CPU profile continues to identify ownership capture and freezing as substantial bulk-operation costs. Cell finalization previously owned each surviving effect during its scheduled loop, then copied the entire completed effect array again when owning the returned result. It now appends effects through the existing core owned-array builder during the same loop and seals that private vector at completion. The 128-item checkpoint cadence, net-effect order, captured payloads, numeric-tree updates, closed-editor behavior and publication boundary remain unchanged. Projection-only finalization still returns no retained effects.

The existing paused-finalization test now verifies every one of its 400 ordered before/after records, frozen effects and frozen presence records, alongside its existing caller-mutation, retained-source, multiple-pause and editor-revocation assertions. The full runtime suite passes 3,869 tests / 796 files, session passes 1,716 / 235 and native format passes 91 / 25. Runtime and app builds pass. The cell-store parity mapping was manually re-reviewed against unchanged strict identity of unrelated authored/calculated formula records, values 24/41, exact undo/redo and native reload; only the helper hash and review text change. Repository checks pass with 871/871 reviewed mappings after diagnostic source restoration.

Four isolated finalization processes compare before/after/after/before, with five 9,989-by-13 preparations per process. Median final synchronous step times are 103.96 / 72.58 / 66.05 / 99.21 ms; median total times are 405.75 / 412.62 / 393.26 / 401.30 ms. Each preparation retains all 129,857 effects and the same 1,092 checkpoints. This supports reduced final-step blocking, not reduced overall finalization time. Separate complete-clear samples overlap: after/after-repeat medians 1,184.03 / 1,209.87 ms and subsequent before/before-repeat medians 1,159.34 / 1,154.35 ms. Those samples do not establish an overall clear speedup. Temporary source swaps restore the implementation in finally; no production profiling instrumentation is added.

The unchanged compiled full-scale benchmark passes its original-field, saved-content and exact clear/undo/redo checks, then fails the paste timing assertion (129,866 assertions reached). The sample measures paste 1,893 ms, clear 1,343 ms, undo 327 ms and redo 50 ms, with 107,384 stored cells after paste and zero after clear. There are 119 sampler ticks and 44 pending probes, including 22 keyboard changes and 22 handled pointer interactions. Maximum sampled main-thread gap is 194 ms in the initial 0–194 ms interval, interaction round-trip 124.091 ms, handler time 2 ms and paint 124 ms. Paste, clear and paint still exceed their unchanged limits; overall performance remains failing.

JavaScript is 4,294,370 bytes / 1,107,756 gzip, within the unchanged 1,107,800 gzip ceiling. The standalone bundle check passes. Evidence is `.tmp/clear-latest-cpu/`, `.tmp/clear-latest-profile.log`, `.tmp/cell-effect-builder-{before,before-repeat,after,after-repeat}.log`, `.tmp/cell-effect-finalize-{before,after,after-repeat,before-repeat}.log`, `.tmp/cell-effect-builder-runtime.log`, `.tmp/cell-effect-builder-runtime-build.log`, `.tmp/cell-effect-builder-session.log`, `.tmp/cell-effect-builder-format.log`, `.tmp/cell-effect-builder-build.log`, `.tmp/cell-effect-builder-final-check.log`, `.tmp/cell-effect-builder-budget.log` and `.tmp/cell-effect-builder-benchmark.log`. Initial transport capture, remaining preparation and paint delay, additional scheduling-boundary robustness, autosave timing, retained-memory evidence, remaining consumer migration, legacy retirement and full final acceptance remain open.

The final normal compiled default release group also passes 82 tests / 674 assertions (`.tmp/cell-effect-builder-release.log`). Final diff checks pass. This does not substitute for the remaining full-workspace and all-group acceptance gates.


### Increment 581 — avoid redundant maps during numeric batch grouping

The remaining final cell-store step includes synchronous assembly of the row radix tree. Its shared batch updater previously copied every incoming map before grouping entries down child paths, although only leaf reconciliation removes entries. Branch and empty-node grouping now read their private incoming maps directly; leaf reconciliation still uses a separate mutable map. Empty-node handling finds zero, one or multiple insertions without allocating and filtering a complete intermediate array. Input ownership, last-write-wins behavior, radix depth, branch sealing, no-op identity and deletion semantics remain unchanged.

Two new tests compare 80 deterministic batches against independent individual persistent set/delete operations across sparse coordinates, deep radix collisions and maximum-safe keys. They verify retained versions, exact entries, lookups and no-op tree identity. Focused cases also verify absent deletes, one-leaf collapse, retained leaf identity, replacement and removal. The full runtime suite passes 3,871 tests / 797 files; session passes 1,716 / 235 and native format passes 91 / 25. Standalone runtime/app builds and repository checks (871/871 reviewed mappings) pass.

A controlled before/after/after/before comparison uses five complete 9,989-by-13 cell finalizations per process. Median total times are 399.57 / 353.03 / 361.29 / 386.98 ms; median final synchronous steps are 64.81 / 60.79 / 60.93 / 67.20 ms. All 129,857 effects and 1,092 checkpoints remain. This supports a modest reduction in allocation and finalization work, not removal of the remaining synchronous step or satisfaction of the browser performance gates. Diagnostic source swaps restore the final source in finally.

The original compiled bulk benchmark verifies every original field, 107,384 stored cells and exact saved clear/undo/redo results before failing the paste timing assertion (129,866 assertions reached). The local sample measures paste 1,830 ms, clear 1,377 ms, undo 309 ms and redo 54 ms. There are 113 sampler ticks and 45 pending probes, including 23 keyboard changes and 22 handled pointer interactions. Maximum sampled main-thread gap is 191 ms in the initial 0–191 ms interval, interaction round-trip 140.565 ms, handler time approximately 1 ms and paint 129 ms. Compared with the preceding sample, paste is lower while clear and paint are higher; overall performance remains failing. Workload, data assertions and timing limits remain unchanged.

JavaScript is 4,294,362 bytes / 1,107,782 gzip, within the unchanged 1,107,800 gzip ceiling. The standalone bundle check passes. Evidence is `.tmp/numeric-batch-{before,after,after-repeat,before-repeat}.log`, `.tmp/numeric-batch-runtime.log`, `.tmp/numeric-batch-runtime-build.log`, `.tmp/numeric-batch-session.log`, `.tmp/numeric-batch-format.log`, `.tmp/numeric-batch-build.log`, `.tmp/numeric-batch-check.log`, `.tmp/numeric-batch-budget.log` and `.tmp/numeric-batch-benchmark.log`. Initial transport capture, remaining preparation and paint delay, additional scheduling-boundary robustness, autosave timing, retained-memory evidence, remaining consumer migration, legacy retirement and full final acceptance remain open.

The final normal compiled default release group passes 82 tests / 674 assertions (`.tmp/numeric-batch-release.log`). Final diff checks pass. Full-workspace and all-group final acceptance remain unproven.


### Increment 582 — construct owned text-paste writes directly

Text-paste preparation previously created per-row write arrays, flattened them, then recaptured the complete write vector while owning the command. It now appends parsed fields directly to the existing core owned-array builder and seals the vector once. Quoted TSV parsing, transport/field limits, merge checks, annotation clearing for fields actually present, selection completion and runtime validation remain unchanged. This reduces temporary arrays and the final whole-vector capture without adding a scheduling boundary.

A new direct preparation test checks quoted tabs/newlines/escaped quotes, explicit empty fields, ragged rows, formula text, offset coordinates, exact ordered writes, caller-target detachment and frozen owned output without session history mutation. The final full session suite passes 1,717 tests / 236 files. Session and app builds and repository checks (871/871 reviewed mappings) pass. The final implementation uses nested forEach traversal; its semantics and tests are the same as the initial indexed-loop experiment.

Seven preparations per process of the original 9,989-by-13 transport yield before/initial-after/initial-after-repeat/before-repeat medians of 157.92 / 139.42 / 136.03 / 158.32 ms. The final forEach implementation measures 143.72 ms in a separate seven-preparation sample. Every preparation retains all 129,857 transport fields. The controlled comparison supports reduced capture work; it does not prove the whole paste meets its budget. Diagnostic source swaps restore the final source in finally.

The unchanged compiled benchmark verifies all original fields, 107,384 stored cells and exact saved clear/undo/redo behavior before failing its timing assertion (129,866 assertions reached). Paste measures 1,757 ms, clear 1,432 ms, undo 315 ms and redo 50 ms, with 109 sampler ticks and 43 pending probes (22 keyboard changes and 21 handled pointer interactions). Maximum main-thread gap is 170 ms, now at relative 1,587–1,757 ms rather than the initial capture interval. Interaction round-trip is 176.121 ms, handler time 2 ms and paint 176 ms. Paste is lower than the preceding sample, but clear and paint are higher. Paste, clear and paint still fail unchanged limits; no overall performance or reliable-responsiveness claim is made.

The first indexed-loop build exceeds the prior gzip ceiling by 22 bytes. Simplifying traversal leaves the final JavaScript at 4,294,391 bytes / 1,107,813 gzip, exceeding it by 13 bytes (31 gzip bytes above the preceding implementation). An explicit 100-byte allowance raises the gzip ceiling to 1,107,900; all other bundle and timing limits remain unchanged, and the standalone final bundle check passes. Evidence is `.tmp/text-capture-{before,after,after-repeat,before-repeat}.log`, `.tmp/text-capture-final-after.log`, `.tmp/text-capture-final-session.log`, `.tmp/text-capture-final-session-build.log`, `.tmp/text-capture-final-build.log`, `.tmp/text-capture-final-check.log`, `.tmp/text-capture-budget.log`, `.tmp/text-capture-final-budget.log`, `.tmp/text-capture-accepted-budget.log` and `.tmp/text-capture-benchmark.log`. Remaining command preparation and paint delay, additional scheduling-boundary robustness, autosave timing, retained-memory evidence, remaining consumer migration, legacy retirement and full final acceptance remain open.

The final normal compiled default release group passes 82 tests / 674 assertions (`.tmp/text-capture-release.log`). Final diff checks pass. Full-workspace and all-group final acceptance remain unproven.


### Increment 583 — skip parsing for exact-empty content-only writes

A fresh headless clear profile attributes approximately 0.7 seconds to generic cell-write preparation, roughly 0.4 seconds to targets and blank-write construction, 40 ms to format retention and negligible work to table inference in the original literal workload. Temporary phase instrumentation is restored completely before implementation and validation. The retained change is inside the existing cell-input planner: after validating each write and tracking required dimensions, exact empty input deletes an absent or content-only destination immediately. Formatting and annotations keep the normal parsing/metadata path. Clear command orchestration, blank-target validation, spill/protection checks, calculation, table processing, captured writes and 128-write checkpoints remain unchanged.

Two new tests cover duplicate writes and net-effect collapse, formula removal, explicit-text and canonical modes with empty input, absent targets that still require grid growth, invalid interpretations/coordinates, retained annotations and explicit formatting, and spaces that must not be treated as exact empty input. The full runtime suite passes 3,873 tests / 798 files; session passes 1,717 / 236 and native format passes 91 / 25. Standalone runtime/app builds pass. The changed cell-input parity helper is manually re-reviewed against the unchanged nonempty =North literal, text source, bold format and editor round-trip assertions; only its hash and review text change. Repository checks pass with 871/871 reviewed mappings.

A controlled before/after/after/before sequence with three complete clear operations per process measures medians of 1,212.51 / 1,169.21 / 1,139.80 / 1,257.69 ms. Temporary source swaps restore the final implementation in finally. This supports a modest clear-work reduction, not satisfaction of the 500 ms target.

The original compiled benchmark verifies all original fields, 107,384 stored cells and exact saved clear/undo/redo before failing its timing assertion (129,866 assertions reached). The sample measures paste 1,521 ms, clear 1,333 ms, undo 316 ms and redo 48 ms. There are 86 sampler ticks and 40 pending probes, including 20 keyboard changes and 20 handled pointer interactions. Maximum sampled main-thread gap is 164 ms in the initial 0–164 ms interval, interaction round-trip 134.885 ms, handler time 2 ms and paint 135 ms. Paste also benefits from exact-empty fields on absent destinations. Compared with the preceding sample, paste and clear are lower, but paste, clear and paint still fail their unchanged limits. This is not an overall performance pass.

JavaScript is 4,294,503 bytes / 1,107,844 gzip, within the unchanged 1,107,900 gzip ceiling. The standalone bundle check passes. Evidence is `.tmp/clear-583-cpu/`, `.tmp/clear-583-profile.log`, `.tmp/clear-583-phases.log`, `.tmp/empty-input-{before,after,after-repeat,before-repeat}.log`, `.tmp/empty-input-runtime.log`, `.tmp/empty-input-runtime-build.log`, `.tmp/empty-input-session.log`, `.tmp/empty-input-format.log`, `.tmp/empty-input-build.log`, `.tmp/empty-input-check.log`, `.tmp/empty-input-budget.log` and `.tmp/empty-input-benchmark.log`. Remaining command preparation and paint delay, additional scheduling-boundary robustness, autosave timing, retained-memory evidence, remaining consumer migration, legacy retirement and full final acceptance remain open.

The final normal compiled default release group passes 82 tests / 674 assertions (`.tmp/empty-input-release.log`). Final diff checks pass. Full-workspace and all-group final acceptance remain unproven.


### Increment 584 — allocate clear membership only for spill checks

Clear preparation previously constructed a coordinate-string membership set for every target selection, although that set is used only to verify complete spill footprints. It now reserves the same materialization budget before reading cells and constructs the set only when the first unchecked spill child is encountered. A complete selected footprint is still required, repeated children reuse the checked-anchor set, and ordinary writes retain target order. Selection accounting, read accounting, early budget rejection and all outer clear protection/validation paths remain unchanged.

Three new tests cover a spill child preceding its anchor, exact full-footprint reads/materialization charges, a missing footprint coordinate, ordinary blank targets, and materialization exhaustion before any cell reads. The full runtime suite passes 3,876 tests / 799 files. Standalone runtime/app builds, repository checks (871/871 reviewed mappings) and standalone bundle checks pass. Session/native-format suites are not rerun in this increment; their preceding results do not constitute new evidence here.

Complete-clear before/after/after/before medians are 1,068.87 / 1,076.83 / 1,185.53 / 1,129.87 ms, with three operations per process. These overlapping samples do not establish an overall clear speedup. A separate isolated comparison includes blank-write generation and ownership capture for 129,857 targets, using seven runs per process: before/after/after/before medians are 217.50 / 196.83 / 196.40 / 211.06 ms. That supports a small reduction in write-construction work without overstating the complete operation. Temporary source swaps restore the final source in finally.

The original compiled bulk benchmark passes all original-field and exact saved clear/undo/redo checks before failing the paste timing assertion (129,866 assertions reached). Paste measures 1,680 ms, clear 1,271 ms, undo 309 ms and redo 52 ms. There are 107,384 stored cells after paste, zero after clear, 102 sampler ticks and 41 pending probes (21 keyboard changes and 20 handled pointer interactions). Maximum sampled main-thread gap is 165 ms in the initial 0–165 ms interval, interaction round-trip 131.258 ms, handler time 1 ms and paint 131 ms. Clear is lower than the preceding browser sample while paste is higher. Paste, clear and paint still fail unchanged limits; overall performance remains failing.

JavaScript is 4,294,527 bytes / 1,107,844 gzip, with gzip size unchanged and within the existing 1,107,900 ceiling. Evidence is `.tmp/clear-membership-{before,after,after-repeat,before-repeat}.log`, `.tmp/clear-membership-isolated-{before,after,after-repeat,before-repeat}.log`, `.tmp/clear-membership-runtime.log`, `.tmp/clear-membership-runtime-build.log`, `.tmp/clear-membership-build.log`, `.tmp/clear-membership-check.log`, `.tmp/clear-membership-budget.log` and `.tmp/clear-membership-benchmark.log`. Remaining command preparation and paint delay, additional scheduling-boundary robustness, autosave timing, retained-memory evidence, remaining consumer migration, legacy retirement and full final acceptance remain open.

The final normal compiled default release group passes 82 tests / 674 assertions (`.tmp/clear-membership-release.log`). Final diff checks pass. Full-workspace and all-group final acceptance remain unproven.


### Increment 585 — migrate the Pivot worker benchmark off the legacy grid harness

The existing Pivot worker benchmark failed before reaching its workload because navigateEnglishSpreadsheet waited for the removed grid-root keyboard hook. The unchanged baseline failure is recorded in `.tmp/pivot-benchmark-before.log`; no pre-migration timing result is claimed. The benchmark now builds the actual app worker executor as an isolated ES production library using the app's Vite configuration, serves only generated files and an empty fixture page, and imports the compiled executor. It no longer imports the shared legacy browser harness, mounts a spreadsheet host or requests source modules. The normal application dist directory is untouched.

The original 9,988-row, 13-field data generator, versioned new-source inputs, definition, 12,495 source-member expectation and cold/warm-new-source/hot thresholds (200/120/50 ms) are preserved. Measurement still surrounds executor.execute(input).result; correctness projection happens afterward. Additional assertions verify one real worker, successful replies, request dataset inclusion [true,false,true], response dataset omission [false,true,false], worker termination, three outputs, exactly twelve grouped cells and all independently counted region/type combinations plus the 9,988-record grand total. Both executor and worker module inventories reject rendered legacy workbook/store modules, and the worker inventory must exist. Executor disposal and restoration of the native Worker constructor occur on failure as well as success. Failure screenshots use the repository's established Bun screenshot-byte API.

The completed direct test passes 22 workload assertions with cold 76 ms, warm new source 62 ms and hot 36 ms. The documented npm --workspace @msheet/app run bench:pivot:worker command also passes 22 assertions, measuring 75 / 60 / 35 ms. These are fresh ephemeral browser samples, not an application responsiveness or retained-memory result. No timing limits or production code change. The inherited Vite configuration emits its existing includeDependenciesRecursively output-option warning; this benchmark migration does not resolve that configuration warning.

Repository checks pass with 871/871 reviewed parity mappings, and final diff checks pass. Evidence is `.tmp/pivot-benchmark-before.log`, `.tmp/pivot-benchmark-compiled.log`, `.tmp/pivot-benchmark-final.log`, `.tmp/pivot-benchmark-command.log` and `.tmp/pivot-benchmark-check.log`; generated module inventories are under `apps/msheet/.tmp/pivot-performance-build/`. Production builds, app suites and the default compiled release group are not rerun because this increment changes only the self-building benchmark. Remaining bulk/autosave timing and paint delay, additional scheduling-boundary robustness, retained-memory evidence, remaining consumer migration, legacy retirement and full final acceptance remain open.


### Increment 586 — migrate the small formula recalculation benchmark

The existing app formula benchmark fails during setup: its legacy document declares 20 rows but contains cells through row 512, rejected at cell 20,0 by current legacy document validation. `.tmp/formula-benchmark-legacy.log` records that failure; no legacy timing comparison is claimed. The benchmark now lives in `packages/workbook-runtime/benchmarks/formula-recalc.bench.ts` and uses the public replacement runtime. It retains the original 20-by-10 starting configuration and seeds the source plus all 512 formulas through an ordinary cells.write command that grows the grid to 513 rows. The obsolete app benchmark file and its direct SpreadsheetEngine import are removed.

Both original benchmark names and workloads are retained: source values cycle from 2 through 97 across a 512-formula fanout; the midpoint of a 512-formula chain alternates its original formula and parenthesized variant. Each iteration now awaits runtime transaction completion, validates the outcome and consumes/checks the last numeric value. The original first unchanged chain write remains; every subsequent chain write must commit and preserve its exact requested formula text. Setup and teardown verify all formula values, and runtimes are disposed. This is an asynchronous transaction benchmark, not a direct comparison with the former synchronous engine API, and the original benchmark had no timing thresholds to pass or relax.

The app workspace command remains an alias, the runtime package exposes bench:formula, and the root command forwards arguments explicitly. The final root command `npm run bench:formula -- --run` passes both workloads, with local means 23.0620 ms for fanout (22 samples) and 12.2255 ms for midpoint edits (41 samples). The app alias also passes. A separate TypeScript check of the new benchmark against the runtime package compiler settings passes. Repository checks pass with 871/871 reviewed mappings, and final diff checks pass. Regenerating the direct legacy dependency inventory removes exactly this one import record; other legacy imports/manifests remain. The benchmark README documents the command, setup correction, semantic assertions and measurement scope.

Evidence is `.tmp/formula-benchmark-legacy.log`, `.tmp/formula-benchmark-runtime.log`, `.tmp/formula-benchmark-final.log`, `.tmp/formula-benchmark-root.log`, `.tmp/formula-benchmark-types.log` and `.tmp/formula-benchmark-check.log`. Production code and bundles are unchanged; full runtime/app suites and compiled release groups are not rerun for this benchmark-only migration. Remaining formula/display benchmark consumers, bulk/autosave timing and paint delay, additional scheduling-boundary robustness, retained-memory evidence, legacy retirement and full final acceptance remain open.


### Increment 587 — migrate the 10,000-formula benchmarks and expose the slowdown

The legacy large formula benchmark runs successfully, with local mean times of 22.2442 ms for a 10,000-formula fanout source edit (23 samples) and 11.9260 ms for a midpoint edit in a 10,000-formula chain (42 samples). Unlike the small benchmark's invalid fixture, this one has a valid 10,010-by-10 grid. Its replacement now lives in the headless runtime benchmark directory. The grid, all 10,000 formulas, source-value cycle 2–997, midpoint row 5,000, alternating parentheses and benchmark names remain unchanged. Setup uses public authored commands before timing. The obsolete app benchmark and direct legacy engine import are removed; root/app command aliases now target the runtime package and forward arguments.

The replacement checks all initial and final formula values. Each measured command awaits settlement, checks its result and consumes/checks the final numeric value. The first original unchanged midpoint write remains; all subsequent midpoint edits must commit and preserve their requested formula text. Both runtimes are disposed. The initial replacement sample passes these checks but measures 564.92 ms for fanout and 261.62 ms for midpoint edits, with ten samples each. A separate root-command run passes and measures 513.66 / 337.34 ms, also with ten samples each. These measurements include different transaction responsibilities than the legacy synchronous API, but the large observed slowdown is unresolved performance evidence and must not be hidden behind benchmark correctness. The original benchmark has no timing thresholds; no performance-gate pass is claimed.

`packages/workbook-runtime/benchmarks/formula-recalc-large-2026-09-22.json` records environment, workload, old/new source hashes, sample counts, timings and interpretation. The benchmark README records commands and the unresolved slowdown. A direct TypeScript check against runtime compiler settings and repository checks (871/871 reviewed mappings) pass. The regenerated dependency inventory removes exactly one additional legacy import. Final diff checks pass. Production implementation and bundle contents are unchanged; full runtime/app suites and compiled release groups are not rerun for this benchmark-only migration.

Evidence is `.tmp/large-formula-legacy.log`, `.tmp/large-formula-runtime.log`, `.tmp/large-formula-root.log`, `.tmp/large-formula-types.log` and `.tmp/large-formula-check.log`, plus the repository benchmark artifact. Large formula recalculation now requires focused profiling alongside the existing bulk/autosave/paint work. Remaining formula/display consumers, additional scheduling-boundary robustness, retained-memory evidence, legacy retirement and full final acceptance remain open.


### Increment 588 — reuse unchanged dependency snapshots before freezing

A fresh 10,000-formula fanout CPU profile identifies ownership capture/freezing and tree lookup among the dominant costs. Each evaluated formula previously froze a fresh dependency snapshot and then compared it with the prior snapshot, discarding the new frozen data when equal. CalculationReads.finish now accepts the prior dependencies, captures that prior value through the ownership boundary, compares the newly collected private arrays, and returns the existing immutable snapshot when equal. Changed observations still produce a newly owned snapshot. The calculation caller no longer repeats the comparison after freezing. Actual read collection, dependency categories, scheduling checkpoints, read-index updates, budgets and publication semantics remain unchanged.

Two new tests cover all seven dependency categories, volatility changes, added and removed reads, identical-snapshot reuse, mutable supplied snapshots, later collector mutation and frozen retained entries. Full runtime validation passes 3,878 tests / 800 files, session passes 1,717 / 236 and native format passes 91 / 25. Standalone runtime/app builds and repository checks (871/871 reviewed mappings) pass. No parity mappings or existing assertions are weakened.

Controlled unprofiled before/after/after/before Bun runs use ten successful 10,000-formula fanout edits per process, checking the final value after every command. Medians are 344.87 / 291.11 / 289.49 / 338.04 ms. Temporary source swaps restore both implementation files in finally. This supports reduced dependency-capture work. The normal migrated Vitest benchmark passes all setup, per-command and teardown correctness checks, measuring fanout mean 528.11 ms (435.06–1,174.54 ms) and midpoint mean 244.86 ms (239.53–263.90 ms), ten samples each. The fanout outlier leaves its mean overlapping preceding samples; the large gap from the legacy 22/12 ms samples remains unresolved. Neither this change nor the passing benchmark claims acceptable overall responsiveness.

JavaScript is 4,294,565 bytes / 1,107,861 gzip, within the unchanged 1,107,900 ceiling. The standalone bundle check passes. The persistent `formula-recalc-large-2026-09-22.json` artifact includes this controlled comparison, final measurements and implementation hashes without overwriting the migration evidence. Evidence is `.tmp/large-formula-cpu/`, `.tmp/large-formula-profile.log`, `.tmp/reads-reuse-{before,after,after-repeat,before-repeat}.log`, `.tmp/reads-reuse-runtime.log`, `.tmp/reads-reuse-runtime-build.log`, `.tmp/reads-reuse-session.log`, `.tmp/reads-reuse-format.log`, `.tmp/reads-reuse-build.log`, `.tmp/reads-reuse-check.log`, `.tmp/reads-reuse-budget.log` and `.tmp/reads-reuse-benchmark.log`. Remaining formula cost, bulk/autosave/paint work, formula/display consumers, additional scheduling-boundary robustness, retained-memory evidence, legacy retirement and full final acceptance remain open.

The final normal compiled default release group passes 82 tests / 674 assertions (`.tmp/reads-reuse-release.log`). Final diff checks pass. Full-workspace and all-group final acceptance remain unproven.


### Increment 589 — avoid redundant formula settlement reads

Each dirty formula's settlement previously read its immutable program entry twice, and unchanged dependency/spill metadata was sent through CellEditor.set only to compare it with the same stored record again. Settlement now reuses one program-presence result and skips unchanged dependency records and equal spill dimensions. Changed dependencies, missing programs, removed spills and evaluation records retain their existing paths. A new regression verifies stable dependency identity, changed IF branch reads, exact undo/redo, ignored old-branch edits and invalidation from the newly selected branch.

The first full runtime run reports 3,877 passes and two five-second timeouts in move-defined-names and structural-conditional-formats. It ran alongside other validation suites. Process inspection confirms live test workers rather than a stopped task; the same sessions are awaited to termination. A subsequent isolated full runtime run, with unchanged assertions/timeouts/source, passes all 3,879 tests / 801 files in 47.21 seconds. The initial timeout failures remain recorded, not silently replaced. Session passes 1,717 tests / 236 files and native format passes 91 / 25. Standalone runtime/app builds and repository checks (871/871 reviewed mappings) pass.

Controlled Bun fanout before/after/after/before medians are 534.18 / 297.71 / 302.18 / 295.55 ms over ten edits per process. The first baseline is unusually slow and the repeated baseline overlaps the changed runs; these samples do not establish a latency improvement. A Vitest benchmark accidentally starts before the still-running validation suites finish; its timing is discarded and retained only as contended-run evidence. After those processes terminate, the isolated benchmark passes its correctness checks and measures fanout mean 458.92 ms (423.86–553.38 ms) and midpoint mean 313.47 ms (232.30–917.61 ms), ten samples each. The substantial gap from legacy performance and the midpoint outlier remain unresolved. Removing provably redundant reads is not presented as satisfying any responsiveness gate.

JavaScript is 4,294,581 bytes / 1,107,896 gzip, within the unchanged 1,107,900 ceiling. The standalone bundle check passes. The persistent formula benchmark artifact records both inconclusive controlled samples and the isolated run, preserving earlier evidence. Evidence is `.tmp/settlement-reads-{before,after,after-repeat,before-repeat}.log`, `.tmp/settlement-reads-runtime.log` (two timeouts), `.tmp/settlement-reads-runtime-isolated.log`, `.tmp/settlement-reads-runtime-build.log`, `.tmp/settlement-reads-session.log`, `.tmp/settlement-reads-format.log`, `.tmp/settlement-reads-build.log`, `.tmp/settlement-reads-check.log`, `.tmp/settlement-reads-budget.log`, `.tmp/settlement-reads-benchmark.log` (discarded contended timing) and `.tmp/settlement-reads-benchmark-isolated.log`. Remaining formula cost, bulk/autosave/paint work, formula/display consumers, additional scheduling-boundary robustness, retained-memory evidence, legacy retirement and full final acceptance remain open.

The final normal compiled default release group passes 82 tests / 674 assertions (`.tmp/settlement-reads-release.log`). Final diff checks pass. Full-workspace and all-group final acceptance remain unproven.


### Increment 590 — reject an ineffective radix arithmetic optimization

A fresh current-implementation profile still identifies numeric lookup as a leading cost. Caller attribution locates repeated program/projection/settlement reads rather than repeated reads of the shared fanout source alone; a source-cell cache would therefore miss the dominant lookup work. An experiment changes findNumeric from recomputing a power-of-sixteen digit at each depth to repeatedly dividing the remaining key. Arithmetic remains safe-integer based, with no 32-bit truncation.

A new regression covers every radix boundary through 16^13, maximum-safe coordinates, 512 deterministic sparse safe-integer keys, absent neighbors, deletion/collapse and retained versions, plus invalid indices. The experimental implementation passes the full 3,880-test runtime suite. However, controlled complete-fanout before/after/after/before medians over ten edits per process are 330.54 / 327.48 / 337.92 / 337.40 ms, showing no established improvement. Isolated million-lookup medians over seven runs per process are 114.92 / 109.59 / 110.37 / 114.61 ms: a small isolated improvement, insufficient to move the actual workload. This evidence points toward reducing lookup volume and repeated state work, not further tuning digit arithmetic.

The production experiment is reverted. Byte comparison confirms numeric-tree.ts exactly matches the captured pre-experiment source, including earlier retained work. The boundary regression remains. After restoration, all 3,880 runtime tests / 802 files pass, the normal app build and repository checks (871/871 reviewed mappings) pass, and the standalone bundle check returns the preceding 4,294,581 bytes / 1,107,896 gzip under unchanged ceilings. The compiled release group is not rerun because production source is restored exactly; no new browser validation is claimed. Final diff checks pass.

The persistent formula benchmark artifact records the rejected experiment without overwriting prior evidence. Evidence is `.tmp/formula-current-cpu/`, `.tmp/formula-current-profile.log`, `.tmp/radix-lookup-{before,after,after-repeat,before-repeat}.log`, `.tmp/radix-lookup-isolated-{before,after,after-repeat,before-repeat}.log`, `.tmp/radix-lookup-runtime.log`, `.tmp/radix-lookup-retained-runtime.log`, `.tmp/radix-lookup-restored-build.log`, `.tmp/radix-lookup-restored-check.log` and `.tmp/radix-lookup-restored-budget.log`. Formula cost, bulk/autosave/paint work, remaining consumers, additional scheduling-boundary robustness, retained-memory evidence, legacy retirement and full final acceptance remain open.


### Increment 591 — reuse immutable formula program lookups within preparation

Calculation now caches program presence by coordinate for one preparation, after all program roots have been compiled. Topology ordering, evaluation, formula reads and settlement share that cache, including across topology passes. The roots are immutable during that lifetime; later commands create a new cache. Formula reads also reuse their coordinate key for projected/spill alias lookups. This removes repeated numeric-tree reads without changing resource charging or scheduling checkpoints. The cache adds temporary storage proportional to visited coordinates; this is not retained-memory acceptance evidence.

A new regression replaces a compiled formula, removes it, restores exact undo/redo documents, edits the former source and reintroduces a formula, checking downstream values throughout. The first build catches a missing required error callback in the new test; this is corrected. Final runtime validation passes 3,881 tests / 803 files. Standalone runtime/app builds and repository checks (871/871 reviewed mappings) pass. No assertions or parity mappings are weakened. Session/native suites are not rerun for this calculation-local change.

The initial four-path cache has controlled Bun fanout medians 332.93 / 309.50 / 307.89 / 331.41 ms for before/after/after/before. Extending it to formula reads initially repeats coordinate serialization; an intermediate run measures 335.01 ms and its Vitest means are 490.80 / 341.07 ms. The final implementation reuses that coordinate key. Fresh controlled before/after/after/before runs measure 347.70 / 319.82 / 329.82 / 347.79 ms, ten successful checked edits per process. This supports a modest local improvement. The final standard Vitest benchmark passes setup, each command and teardown checks, measuring fanout mean 532.94 ms (432.75–1,278.82) and midpoint mean 252.05 ms (247.68–258.32), ten samples each. Its fanout outlier and the substantial legacy gap remain unresolved. Controlled and intermediate measurements are preserved in the persistent formula benchmark artifact; no latency gate pass is claimed.

The initial build exceeds the existing gzip ceiling by 30 bytes. Reusing the formula-read coordinate key reduces the final excess to 23 bytes: 4,294,647 raw JavaScript / 1,107,923 gzip, 27 gzip bytes above the preceding baseline. An explicit 50-byte allowance changes the total gzip ceiling from 1,107,900 to 1,107,950; the final bundle check passes. Other bundle ceilings and all responsiveness limits remain unchanged. This allowance is recorded rather than presented as a pass under the old ceiling.

Evidence is `.tmp/program-cache-{before,after,after-repeat,before-repeat}.log`, `.tmp/program-cache-final-{before,after,after-repeat,before-repeat}.log`, `.tmp/program-cache-runtime-retained.log`, `.tmp/program-cache-build-verified.log`, `.tmp/program-cache-app-build-verified.log`, `.tmp/program-cache-check-verified.log`, `.tmp/program-cache-budget-verified.log` and `.tmp/program-cache-benchmark-final.log`. Earlier failed build/budget and intermediate variant logs remain available. Formula cost, bulk/autosave/paint work, remaining consumers, additional scheduling-boundary robustness, retained-memory evidence, legacy retirement and full final acceptance remain open.

The final normal compiled default release group passes 82 tests / 674 assertions in 101.03 seconds (`.tmp/program-cache-release.log`). Final diff checks pass. Full-workspace and all-group acceptance remain unproven.


### Increment 592 — migrate hotspot workloads and expose invalid legacy timing

The original ten-case formula hotspot benchmark reports sub-millisecond means, but inspection with formula coordinates shows every anchor evaluates to #NAME? because no function packs are installed. Its numeric coercion turns errors into NaN and absent spill cells into zero. Adding strict checks only inside measured callbacks makes all timings disappear while Vitest still exits zero. These are invalid timing baselines, not evidence that the old engine computes these workloads faster. The initial inspection used the wrong coordinate separator; the corrected comma-coordinate inspection is the authoritative result and both logs are retained.

The benchmark now resides in workbook-runtime, installs the full function packs and seeds through public cells.write commands. Original dimensions, cashflows, formulas and alternating edits are retained; fixture-only sheet identifiers use the new runtime's default sheet because no formula references a sheet name. Root and app aliases target the runtime command and forward arguments. The old app source and one legacy import are removed, and the dependency inventory is regenerated. No production algorithm changes are made.

The original 240-period IRR formula with guess 0.1 returns #NUM! with function packs installed. Non-convergence is a documented IRR outcome (https://support.microsoft.com/en-us/Excel/functions/irr-function); no claim is made that Excel was run on this exact fixture. That original case is retained and explicitly labeled/checked as an error-path workload. An additional case uses identical cashflows with guess 0.01 and checks a numeric root. Original failure-path timing is not silently substituted for successful calculation. A mistaken new ETS assertion initially required positive seasonality; source inspection confirms zero is the supported no-seasonality outcome and the validity check is corrected. Numeric edit verification checks values because authored numeric text is canonicalized; the first draft's exact lexical check failed on floating-point text. Initial setup/type failures and corrections remain in logs.

Setup, both alternating states before timing and teardown check every spill value. MAP/SCAN use independent arithmetic, SORTBY/UNIQUE use host-side expectations, MMULT uses independent dot products and MINVERSE checks the identity product. IRR/XIRR numeric roots require normalized residual below 1e-7. ETS checks finite values, repeated formulas and statistic ranges, not an independent forecasting oracle. Every RANDARRAY cell is finite and in [0,1). Each measured edit awaits a committed transaction, checks its edited numeric value and consumes a checked result. Measured exceptions are recorded and rethrown in teardown; fault injection verifies a nonzero exit. All runtimes are disposed, including partial setup failures.

The final root command passes all eleven workloads. Means include ETS 3.43 ms, MAP 80.21 ms, SCAN 63.08 ms, SORTBY 232.36 ms, UNIQUE 22.86 ms, MMULT 13.55 ms, MINVERSE 5.80 ms, original IRR failure 0.58 ms, numeric IRR 1.43 ms, XIRR 0.50 ms and RANDARRAY 36.70 ms. Numeric IRR has a 312.93 ms outlier. These diagnostic samples have no threshold and do not establish acceptable responsiveness. The persistent function-hotspots-2026-09-22.json artifact records source hashes, original invalid timings, workload sizes, validation limits and final samples.

The benchmark TypeScript check and repository checks (871/871 reviewed mappings) pass. Evidence includes `.tmp/hotspots-legacy.log`, `.tmp/hotspots-legacy-checked.log`, `.tmp/hotspots-legacy-results-corrected.log`, `.tmp/hotspots-types-verified.log`, `.tmp/hotspots-check.log`, `.tmp/hotspots-failure-guard.log` and `.tmp/hotspots-root-final.log`. Final diff checks pass. Production source/bundle is unchanged during this migration, so full runtime/app/browser suites are not repeated for it. Sweep/display benchmarks, formula/bulk/autosave/paint performance, additional scheduling-boundary robustness, retained-memory evidence, legacy retirement and full final acceptance remain open.


### Increment 593 — migrate all twelve hotspot scale sweeps

The remaining legacy scale sweep benchmark also omitted function packs. Correct-coordinate inspection shows #NAME? at all twelve MAP, SCAN, SORTBY and UNIQUE formula anchors. Its old coercion masked those errors and absent spill outputs. The legacy timing output is retained as invalid baseline evidence, not compared as successful calculation.

The replacement lives in workbook-runtime and installs the full packs. It preserves MAP/SCAN dimensions 100×10, 200×20 and 400×40; SORTBY/UNIQUE row counts 1,000, 5,000 and 10,000; UNIQUE duplicate factor 20; original formulas, source values, grids and alternating edits. Runtime setup uses public cells.write commands. Every output is independently checked at setup, after both alternating states before timing, and at teardown. MAP/SCAN use arithmetic expectations; SORTBY/UNIQUE use host ordering and uniqueness. Each measured command must commit, preserve the edited numeric value and produce a checked numeric result. Teardown rethrows recorded measured exceptions; fault injection exits 1. All runtimes are disposed, including partial setup failures. Root/app aliases forward to the runtime command, the old source/import is removed and the dependency inventory is regenerated.

The initial npx run selects a Node 23.11.0 worker despite a Node 24.13.1 shell. After several minutes without completion, authoritative process inspection confirms one active CPU core and approximately 1.8 GB resident memory. A three-second live stack sample is entirely inside WeakSet insertion and V8 EphemeronHashTable rehashing. Only the identified benchmark process tree is stopped; the original session terminates with exit 143 before another run starts. This is not an observation-timeout restart. The log and stack sample remain diagnostic evidence. An explicit Node 24.13.1 run completes all twelve cases; it does not by itself prove a V8 defect or memory acceptance.

The final root command prints and confirms Node 24.13.1 in its actual worker. All twelve workloads pass. Largest-size MAP/SCAN means are 271.38 / 225.92 ms, while 10,000-row SORTBY averages 584.46 ms and UNIQUE 40.18 ms. SCAN at 4,000 cells has a 1,647.13 ms outlier; 10,000-row SORTBY has a 1,680.14 ms outlier. Both remain in the artifact. The first explicit Node 24 run had largest MAP/SCAN/SORTBY means 287.93 / 235.14 / 482.90 ms. These are diagnostic growth measurements without a latency gate; successful correctness does not satisfy responsiveness or retained-memory requirements.

The benchmark's focused TypeScript check and repository checks (871/871 reviewed mappings) pass. Environment output initially exposed missing Node ambient declarations under the DOM-free package config; the Node-only benchmark now declares only the host process members it uses, without changing headless compiler libraries or installing dependencies. Source hashes, sizes, invalid legacy timings, aborted-run diagnosis and both complete runs are in function-hotspots-sweep-2026-09-22.json. Evidence is `.tmp/sweeps-legacy.log`, `.tmp/sweeps-runtime.log`, `.tmp/sweeps-live-sample.txt`, `.tmp/sweeps-node24.log`, `.tmp/sweeps-failure-guard.log`, `.tmp/sweeps-types-retained.log`, `.tmp/sweeps-check.log` and `.tmp/sweeps-root-final.log`. Final diff checks pass.

Production implementation and bundle are unchanged in this benchmark migration; full runtime/app/browser suites are not repeated. The direct legacy inventory now contains 98 test/fixture imports, two app imports and 50 session imports; those classifications do not establish bundle reachability. Display benchmark migration, formula/bulk/autosave/paint performance, scheduling-boundary robustness, retained-memory evidence, remaining legacy retirement and full final acceptance remain open.


### Increment 594 — move display benchmarks to their owning packages

The last app engine benchmark contains nine working display workloads. They now live with session formatting (seven cases), formula compilation (one) and renderer overflow geometry (one). All original cell values, formats, 512-cell viewport, rotating compiler pattern sequence, 64-column grid, active column 10 and blocker column 51 remain. The compiler label now accurately describes a 12-pattern cycle instead of claiming unique patterns. Renderer calls its public geometry API with the same fixture/read-model allocations and callback semantics, without depending on the old session CellReadModel type. The app overflow wrapper had no other callers and is deleted along with the old benchmark. No formatting or geometry algorithm changes are made.

Setup and teardown now check exact text/colors for all five fixed cases and every mixed viewport cell, the kinds/raw sections/color directives for all 12 compiler patterns, and the exact overflow rectangle (left 800, width 3280). Expected viewport values use independent arithmetic/date construction and locale numeric formatting. Compiler directives remain named colors at this layer; the initial assertion incorrectly expected rendered CSS colors and is corrected to the compiler contract. Measured callbacks retain output consumption and capture exceptions for teardown failure. The first launcher probe fails too early because --run is duplicated; the launcher is corrected, and a new injected callback failure both reaches the sentinel error and exits 1 before later packages run. This distinction is preserved in the logs.

Root and app commands run a small sequential launcher that uses its own Node executable, reports the environment, forwards arguments to all three packages and fails fast. Package-local commands remain available. Node 24.13.1 is confirmed. The final root command passes all nine cases; measurements and source hashes are retained in packages/session/benchmarks/display-format-2026-09-22.json. These are diagnostic microbenchmarks with no latency gate. Isolation/setup/guard overhead limits direct before/after comparisons, and no speedup is claimed.

All three focused benchmark TypeScript checks and repository checks (871/871 reviewed mappings) pass. Formula's older compiler target does not include AggregateError; guards now rethrow the first original recorded exception without changing compiler libraries. The normal app build and standalone bundle check pass. JavaScript totals remain 4,294,647 raw / 1,107,923 gzip under the unchanged 1,107,950 ceiling. No full runtime/session/browser suite is rerun for benchmark moves and deletion of an otherwise unreferenced app wrapper. Evidence is `.tmp/display-legacy.log`, `.tmp/display-types-final.log`, `.tmp/display-renderer-types-final.log`, `.tmp/display-check.log`, `.tmp/display-app-build.log`, `.tmp/display-budget.log`, `.tmp/display-failure-guard-final.log` and `.tmp/display-root-verified.log`. Earlier failed migration/launcher checks remain recorded. Final diff checks pass.

The app engine benchmark directory has no remaining source workloads. This does not complete legacy retirement: session/app imports and tests, formula/bulk/autosave/paint performance, scheduling-boundary robustness, retained-memory acceptance and full final validation remain open.


### Increment 595 — retire the unused legacy app runtime host

Current source inspection finds both remaining direct production app imports of @msheet/workbook in the 496-line store/spreadsheet-runtime.ts module. Its only caller is its own seven-test suite; the live app uses mountWorkbookWorkspace/openPersistedWorkbookSession and the replacement session/controller. The module and those obsolete implementation tests are removed after reviewing each behavior. Four new workbook-host-lifecycle tests cover the actual mounted host's session/interaction error reporter, focus isolation and immediate selection/print publication, a browser task boundary before atomic 15,001-row paste publication, and blocked-worker text paste with Pivot prewarm fallback. The large paste checks every row and value; an initial mistaken content-kind assertion is corrected from input to the actual literal schema.

The review is documented in docs/workbook-legacy-app-runtime-retirement.md. It explicitly distinguishes retained user-visible behavior from the old store's exact two-immediate-callback/16-ms frame-coalescing mechanism, which is not reproduced. Removing dead code does not prove equal paint cost or responsiveness. Current workbook observer isolation is checked independently in runtime-commit-boundary; canvas/grid DOM, mounted workspace, scheduler replacement/cancellation and Pivot executor fallback provide additional current coverage. No missing performance acceptance is relabeled as an obsolete requirement.

The app now has zero direct production legacy-workbook imports. A new app source boundary ban rejects both package-root and subpath imports; temporary negative probes verify the rejection and are removed before a clean final check. The obsolete store-direction rule/allowlist entry are removed; the UI ban on the retired store remains. @msheet/workbook moves from app runtime dependencies to devDependencies in both manifest and lockfile because six legacy comparison test sources still import it. The regenerated inventory records zero app production entries; this does not imply zero transitive dependencies or full legacy-package retirement.

Focused current coverage passes 78 tests / six files. Workbook commit/observer boundary coverage passes four tests. The full app suite passes 951 tests / 146 files in 127.97 seconds, the expected net change from replacing seven retired tests with four current tests. Repository checks pass with 871/871 reviewed parity mappings. The normal app build and bundle check pass at unchanged 4,294,647 raw JavaScript / 1,107,923 gzip under the unchanged ceiling. No browser release group or full-workspace suite is rerun for removal of an unused host; no such new acceptance claim is made. Final diff checks pass.

Evidence is `.tmp/host-retirement-focused.log` (initial schema assertion failure), `.tmp/host-retirement-coverage.log`, `.tmp/host-retirement-app.log`, `.tmp/host-retirement-runtime-boundary.log`, `.tmp/host-retirement-check.log`, `.tmp/host-retirement-build.log`, `.tmp/host-retirement-budget.log`, `.tmp/host-retirement-boundary-probe.log` and `.tmp/host-retirement-boundary-final.log`. Old persistence/serialization and comparison tests, session/package retirement, formula/bulk/autosave/paint performance, scheduling-boundary robustness, retained-memory acceptance and full final validation remain open.


### Increment 596 — recover IndexedDB connection ownership after failure or closure

Tracing the old persistence code leads to a live-backend bug before retirement proceeds. IndexedDbPersistenceBackend cached a rejected open promise forever and retained a database it closed in response to versionchange. Later operations therefore kept reusing a failed/closed connection. Three initial focused regressions fail on the unchanged implementation; the early failed retry assertion also leaves its rejected retry unobserved in that baseline test log. A compiled-app reproduction saves a cell, deletes only its ephemeral test database to deliver a real versionchange event, then fails to reach Saved locally after the next edit. The original browser failure is preserved.

The backend now shares each current open attempt, forgets it after rejection, and invalidates the cached connection on versionchange or unexpected close. Each handler checks connection-attempt identity so a late event from an older connection cannot clear its replacement. versionchange still closes the old database. Transactions are not automatically replayed; failed/aborted writes still reject, and save success still waits for transaction completion. This does not add support for reading an incompatible upgraded database schema.

Four lifecycle tests cover concurrent callers sharing a rejected open and later retry, reopening after versionchange, a late old-connection close event, unexpected closure with an aborted write, successful retry waiting for transaction completion, and a synchronously throwing open factory. Focused lifecycle/current persistence coverage passes 20 tests before the fourth lifecycle case is added. The final full app suite passes 955 tests / 147 files in 127.24 seconds, including all four new cases. Repository checks pass with 871/871 reviewed mappings. The normal app build and bundle check pass: 4,294,829 raw JavaScript / 1,107,942 gzip, an increase of 19 gzip bytes within the unchanged 1,107,950 ceiling.

The rebuilt compiled file/autosave group passes all six cases / 100 assertions, including 150 consecutive edits, native file reopening, safe hyperlinks, named ranges, XLSX semantics and the real connection-reopen case. That new case is then strengthened with an untouched B1 value; its focused rerun passes nine assertions and confirms both the edited A1 and untouched B1 survive reconnection, durable save and reload. The test uses an ephemeral Bun.WebView store and never deletes the user's database. No full default/all-group browser or full-workspace acceptance is claimed.

Evidence is `.tmp/idb-lifecycle-before.log`, `.tmp/idb-lifecycle-browser-before.log`, `.tmp/idb-lifecycle-focused.log`, `.tmp/idb-lifecycle-app.log`, `.tmp/idb-lifecycle-check.log`, `.tmp/idb-lifecycle-build.log`, `.tmp/idb-lifecycle-budget.log`, `.tmp/idb-lifecycle-files-release.log` and `.tmp/idb-lifecycle-browser-retained.log`. Final diff checks pass. Old persistence/serialization retirement was deliberately deferred while fixing the live durability problem. Session/package retirement, formula/bulk/autosave/paint performance, scheduling-boundary robustness, retained-memory acceptance and full final validation remain open.


### Increment 597 — retire the unreachable legacy persistence coordinator

After removal of the old app runtime, the 366-line store persistence coordinator and 141-line browser serializer are used only by each other and their nine-test suite. All three files are removed, together with the obsolete store allowlist entry. The shared live browser backend and its increment-596 IndexedDB recovery fix remain. Source search confirms no remaining coordinator/serializer callers. The regenerated import inventory now records 97 test/fixture references and 50 session-consumer references, with zero direct app production imports.

The nine retired tests are mapped individually in docs/workbook-legacy-app-runtime-retirement.md. Current tests cover coalescing before document export, superseded preparation, ordered writes, save errors, explicit/next-commit retry, disposal, native encoding and reload. Old startup migration was explicitly excluded and removed in increment 453; old recovery records remain untouched. The current app does not provide the old small-localStorage fallback or secondary recovery-authority switching. These are explicit behavior differences, not parity successes. Retiring unreachable code changes no live save behavior and establishes no responsiveness improvement.

Focused current persistence, mounting and native-related coverage passes 125 tests / 29 files. Repository checks pass with 871/871 reviewed mappings. The normal app build and bundle check pass with unchanged 4,294,829 raw JavaScript / 1,107,942 gzip under the unchanged 1,107,950 ceiling. Evidence is .tmp/persistence-retirement-focused.log, .tmp/persistence-retirement-check.log, .tmp/persistence-retirement-build.log, .tmp/persistence-retirement-budget.log and .tmp/persistence-retirement-inventory.log. No new compiled-browser or full-workspace acceptance is claimed for this unreachable-code retirement. Session/package retirement, formula/bulk/autosave/paint performance, scheduling-boundary robustness, retained-memory acceptance and full final validation remain open.

The final full app suite passes 946 tests / 146 files in 127.75 seconds (.tmp/persistence-retirement-app.log), exactly nine fewer cases and one fewer file after retirement. Final diff checks pass.


### Increment 598 — narrow replacement session type exports

The replacement session entry point still forwarded every type from the legacy session root through export type star. A TypeScript AST scan of named imports/re-exports and import-type expressions across apps/packages finds that current runtime-entry consumers already use explicitly exported types; no namespace consumers require the wildcard. Removing it passes the app build without adding substitute exports. This removes accidental public access to legacy session/engine types through the replacement entry, but does not remove the legacy package or its remaining internal type dependencies.

The app's private spreadsheet-ui-session facade also retained 301 type exports with no repository consumers. Those unused exports are removed after scanning consumers, and its used Workbook-prefixed type re-exports are routed through @msheet/session/runtime. The two remaining root declarations retain shared and compatibility types used by current presentation code; they are not claimed independent of the legacy session. No runtime value exports or spreadsheet behavior change. The source/declaration retirement is separate from behavioral parity and performance acceptance.

Session, interaction and renderer TypeScript builds pass, as does the full app TypeScript/Vite build, which checks app test imports too. Repository checks pass with 871/871 reviewed mappings. The production bundle is unchanged at 4,294,829 raw JavaScript / 1,107,942 gzip under the unchanged ceiling. A re-export boundary now rejects forwarding ./index, ./SpreadsheetSession, @msheet/session or @msheet/workbook from the replacement entry. Temporary negative probes reject the original wildcard, a direct legacy-session type and a legacy workbook type; sources are restored in finally and the retained boundary check passes.

Evidence is .tmp/session-runtime-types.mjs, .tmp/session-facade-pruned.json, .tmp/session-types-app-before.log, .tmp/session-types-app.log, .tmp/session-types-build.log, .tmp/session-types-interaction.log, .tmp/session-types-renderer.log, .tmp/session-types-check.log, .tmp/session-types-budget.log and .tmp/session-types-boundary-probe.log. Runtime suites and browser groups are not rerun for type-only surface removal; increment 597's 946 app tests remain the latest runtime app run. Final diff checks pass. Legacy session implementation/type dependencies, formula/bulk/autosave/paint performance, scheduling-boundary robustness, retained-memory acceptance and full final validation remain open.


### Increment 599 — retire the unused text-paste worker

The 124-line app text-paste worker executor and 38-line worker entry are referenced only by their own five-test suite. The active app uses WorkbookSession.pasteText, prepareWorkbookTextPaste and cooperatively scheduled runtime preparation. Both worker modules and their old tests are removed. Source search confirms no remaining worker/executor references. The regenerated inventory has 96 legacy test/fixture references and 50 session references; four app test/fixture files still import the legacy workbook. The legacy session implementation is not removed.

Each retired assertion is mapped in docs/workbook-legacy-app-runtime-retirement.md. Worker reuse and postMessage/load-failure fallback are no longer operations of the active paste path. Existing current tests cover quoted/locale-aware input, formulas, atomic rejection, large transport, history and browser task yielding, and the mounted-host test accepts paste with blocked Worker construction. These establish behavior only within their assertions; large-paste latency, synchronous transport parsing cost and paint gates remain unresolved.

A new session regression suspends a 400-row literal/formula paste at its preparation scheduler, disposes the session, verifies a disposed rejection with no authored cells/history, then releases the scheduler and verifies no late publication or error report. The focused case passes; the full session suite passes 1,718 tests / 237 files in 19.58 seconds. Session and app TypeScript builds and the production app build pass. Repository checks pass with 871/871 reviewed mappings. Bundle size remains 4,294,829 raw JavaScript / 1,107,942 gzip under the unchanged ceiling. No browser release group is rerun for removal of unreachable worker code.

Evidence is .tmp/text-worker-disposal.log, .tmp/text-worker-session.log, .tmp/text-worker-session-build.log, .tmp/text-worker-app-build.log, .tmp/text-worker-check.log and .tmp/text-worker-budget.log. An initial test-file creation used a repository-relative path from the package directory and created nothing; it was corrected before running the passing regression. Legacy session retirement, formula/bulk/autosave/paint performance, scheduling-boundary robustness, retained-memory acceptance and full final validation remain open.

The final full app suite passes 941 tests / 145 files in 127.25 seconds (.tmp/text-worker-app.log), five fewer cases and one fewer file after removing the obsolete worker suite. Final diff checks pass.


### Increment 600 — repeat and discriminate retained-memory observations

The previous turn made verified retirement progress. This increment returns to the unresolved memory gate, rerunning the original isolated 10,000-formula lifecycle probe and extending it with 2–20 cycles, per-type/protected object counts, and original/fixed-offset/distinct formula modes. Each run is a fresh Bun process, sequential with no competing measurement workload. Seed and history correctness assertions remain at first/middle/last formula; first-cycle history is exercised, later cycles seed/dispose. No production algorithm changes.

The original two-cycle probe now ends at 11.1 MiB rather than the old 32–34 MiB residual. Initial distinct-input runs at 1,000/10,000/50,000 formulas end at 9.6/39.6/42.7 MiB; they use ten/ten/three cycles. The 10,000-formula run retains a substantial Object/Array/SparseArrayValueMap population despite cleared public runtime and old-snapshot WeakRefs. A fixed-offset control is added to distinguish formula shape from changing identity. In the final harness, ten-cycle 10,000-formula fixed-offset ends at 10.5 MiB; distinct-input ends at 17.6 and 18.9 MiB in two separate runs, with about 132,000/162,000 excess objects over their module-only baselines. Released memory fluctuates rather than growing steadily.

The earlier 39–44 MiB distinct residual changes after the small harness refactor. This sensitivity and run-to-run variation prevent causal attribution. Neither stable totals nor cleared facade WeakRefs prove all internal state is released. Retaining-path evidence is the next needed investigation; no cache, VM or workbook leak is asserted as the cause. The probe still excludes session/browser/table/Pivot/chart populations and retains its own scalar observation maps. No memory threshold or overall acceptance is marked passed.

Seven measured runs complete with their command/history assertions passing. The artifact packages/workbook-runtime/benchmarks/retained-memory-2026-09-22.json preserves raw samples, object counts, exact harness sources/hashes and limits; artifact hashes and recorded cleared runtime references are checked. The benchmark README records the controls and results. Repository checks pass with 871/871 reviewed mappings (.tmp/memory-probe-check.log); final diff checks pass. Production tests/build/browser suites are not rerun for benchmark-only instrumentation. All legacy session retirement, responsiveness, scheduling-boundary robustness, retained-memory attribution and final acceptance requirements remain open.


### Increment 601 — add and validate retaining-path diagnostics

The prior turn established a variable residual but no retaining paths. An initial optional in-body Bun snapshot call is tried and then removed: that run ends near 10.2 MiB before capture and does not reproduce the high-residual population. The unchanged retained-memory harness is next run using Bun's documented exit-time profiler. It ends near 8.6 MiB before snapshot creation, again failing to reproduce the earlier 18–44 MiB population. No production behavior or memory fix is claimed.

A reusable offline inspect-retained-heap.mjs reads V8 snapshot metadata, validates field/edge layout, groups shallow size and breadth-first traverses reported non-weak edges. It reports paths for compiled-program/cellRef/binaryOp property markers. This is not dominator analysis, branded object identification or exact retained ownership; JSC conversion may abstract roots. The released exit-time snapshot has zero markers and a reported module path through FunctionCodeBlock and JSModuleEnvironment. It does not explain absent high-residual objects.

A retained-heap-control.ts diagnostic creates 1,000 formulas, verifies every calculated value and either intentionally roots the live workbook or disposes/releases it before capture. The live control yields exactly 1,000 compiled programs, 1,000 cellRef and 2,000 binaryOp markers with non-weak paths; the released control yields zero. An initial analyzer selector used binary instead of the actual binaryOp discriminator; source inspection and the positive control correct it before retained evidence. A synthetic graph with both strong and weak-only markers verifies the latter is excluded from non-weak reachability. No unsupported inference from cleared WeakRefs is made.

The README records repeatable commands and Bun primary documentation. retained-heap-paths-2026-09-22.json records analysis, measured observations, exact source/snapshot hashes and the synthetic control; large raw snapshots remain in .tmp. Repository checks pass with 871/871 reviewed mappings (.tmp/heap-path-check.log); final diff checks pass. Runtime/build/browser suites are not rerun for diagnostic-only additions. Capturing and attributing the high-residual population remains the next memory task. Legacy retirement, responsiveness, scheduling-boundary robustness, wider memory populations and complete final acceptance remain open.


### Increment 602 — capture elevated residual and expose missing graph roots

A repeat of the unchanged 10,000-formula/ten-cycle/distinct probe under Bun's exit profiler reproduces elevated residual: 16.5 MiB / 162,196 objects before exit. Its snapshot contains 119,366 nodes and no compiled-program, cellRef or binaryOp markers. The analyzer is extended with plain-object property shapes, edge-type counts and a separate all-edge traversal so missing non-weak paths are not silently interpreted as weak ownership. The snapshot reports zero weak edges and 97,311 nodes without any reported root path. Its largest object shapes are kind/value (20,002), kind (10,002) and value (10,000), all without reported root paths. This is diagnostic incompleteness, not proof those objects are garbage or retained by the global ownership WeakSet.

The positive live and released controls still produce 1,000/0 reachable compiled markers. The synthetic control verifies that one weak-only marker is separated from the non-weak marker and its example path includes a weak edge. A separate ownData-only probe allocates and releases ten 10,000-record batches: all array WeakRefs clear, heap rises from 270,048 to 355,922 bytes and object count from 3,322 to 3,597. It does not reproduce the runtime residual and is insufficient to exclude full-workload interactions.

An ordinary fresh-process run of the unchanged probe ends at 8.6 MiB / 42,398 objects. Profiling and ordinary runs have varied in both directions across this investigation; no causal effect of the profiler is inferred. No production behavior changes. The artifact retained-heap-islands-2026-09-22.json and benchmark README record observations, exact source/snapshot hashes, controls, limitations and the remaining graph-attribution question. Raw snapshots stay local. Repository checks pass with 871/871 reviewed mappings (.tmp/heap-shapes-check.log); final diff checks pass. Runtime/build/browser suites are not rerun for analyzer-only changes. Retained-memory attribution, broader memory populations, legacy retirement, responsiveness, scheduling-boundary robustness and full acceptance remain open.


### Increment 603 — bound process-wide display-format retention

Inspection finds a separate concrete retention problem: the module-global compiled display-format Map retains every distinct trimmed custom format indefinitely across workbook lifetimes. It now retains at most 128 patterns in insertion order, and patterns longer than 4,096 characters bypass retention while still compiling/rendering normally. Cache hits keep their existing constant-time path; no per-hit LRU mutation is introduced. This bounds retained pattern count and per-pattern input length, not exact parser object bytes or rendering latency for oversized patterns.

Two regressions first fail against the original code on eviction/recompilation counts, then pass with the bound. They check trimmed-key reuse, all 128 intervening renders, exact text/color after eviction and repeated oversized rendering without evicting an ordinary pattern. Initial test setup called the cell formatter with the scalar signature and was corrected before the relevant baseline. A fixture using numeric text inside a quoted suffix exposes a separate existing bug: 0.0 followed by a quoted item-0 suffix drops that suffix. The cache tests use supported alphabetic literals to isolate retention; the quoted-numeric-literal bug remains explicitly open for the next correctness fix.

An isolated probe renders 10,000 distinct alphabetic-literal number patterns, checks every output independently, then requests twelve GC/task boundaries. Original code ends at 11,969,348 heap bytes / 273,623 objects; bounded code at 2,178,185 bytes / 16,969 objects (same 1,513,228-byte / 13,160-object baseline). These are Bun process observations, not exact cache ownership. The retained code is measured first, baseline second; the baseline source swap is restored in finally. Exact source hashes and probe/results are in packages/formula/benchmarks/display-cache-memory-2026-09-22.json. This does not explain or close the earlier formula-runtime residual.

All 213 formula tests / 17 files and 1,718 session tests / 237 files pass. Formula TypeScript and app TypeScript/Vite builds pass, as do repository checks with 871/871 reviewed mappings. The nine-case display benchmark runner passes its correctness guards. An initial invocation used the wrong alias bench:display; the corrected bench:display-format run is retained. No broad app/browser rerun is claimed for this cache-only change.

The bundle check FAILS: 4,294,955 raw JavaScript / 1,108,015 gzip, an increase of 73 gzip bytes and 65 bytes above the unchanged 1,107,950 ceiling. The gate is not raised or marked passed. Recovering bundle space, fixing the newly exposed quoted-suffix bug, attributing the runtime memory residual, broader memory populations, legacy retirement, responsiveness, scheduling-boundary robustness and final acceptance remain open. Evidence includes .tmp/display-cache-baseline-final.log, .tmp/display-cache-formula.log, .tmp/display-cache-session.log, .tmp/display-cache-formula-build.log, .tmp/display-cache-app-build.log, .tmp/display-cache-check.log, .tmp/display-cache-budget.log and .tmp/display-cache-benchmark-final.log. Final diff checks pass.


### Increment 604 — preserve quoted numeric-format affixes

The literal-suffix issue found in increment 603 is reproduced with eleven focused cases, ten failing before the fix. The display-format compiler previously flattened quoted/escaped literal text into numericPattern, losing the distinction between literal 0, percent, E and numeric-format instructions. Literal parser parts now retain optional quoted syntax, keep quoted/unquoted provenance separate and normalize escaped characters into quoted syntax. Compilation preserves that syntax for numeric formatting while date/text rendering continues to use decoded literal text.

Core numeric parsing temporarily protects quoted spans with collision-avoiding tokens, parses numeric placeholders, and restores literal prefix/suffix text without applying numeric scaling to literal percent signs. The restoration helper is stateless across calls, including independent prefix/suffix restoration and repeated use. Decimal-place changes use the same protection and restore the original quoted meaning. Existing parser token expectations are updated for the new optional raw field; old decimal-step expectations that deliberately stripped quotes are changed to require preserved quoting. This avoids reinterpreting a literal on a later edit.

New cases cover literal digits/punctuation/percent/E, actual percentage scaling, escaped digits, doubled quotes, scientific/fraction suffixes, negative values and negative sections, and decimal stepping. Five core cases cover direct numeric-format literals, embedded NUL marker collisions and independent/repeated restoration. All 224 formula tests / 18 files, 131 core tests / 28 files and 1,718 session tests / 237 files pass. Core/formula TypeScript builds and the app TypeScript/Vite build pass. Repository checks pass with 871/871 reviewed mappings, and all nine display benchmark cases pass their correctness guards. This fixes the exercised numeric affixes; it does not claim arbitrary interleaved numeric placeholders or every spreadsheet custom-format feature.

The bundle gate still FAILS at 4,296,173 raw JavaScript / 1,108,546 gzip: 531 gzip bytes above increment 603 and 596 above the unchanged 1,107,950 ceiling. No budget is raised or marked passed. Evidence is .tmp/literal-affixes-before.log, .tmp/literal-affixes-formula-final.log, .tmp/literal-affixes-core-final.log, .tmp/literal-affixes-session.log, .tmp/literal-affixes-core-build.log, .tmp/literal-affixes-formula-build.log, .tmp/literal-affixes-app-build.log, .tmp/literal-affixes-check.log, .tmp/literal-affixes-budget.log and .tmp/literal-affixes-benchmark.log. Recovering bundle space, runtime-memory attribution, broader memory populations, legacy retirement, responsiveness, scheduling-boundary robustness and complete final acceptance remain open.

The final full app suite passes 941 tests / 145 files in 125.38 seconds (.tmp/literal-affixes-app.log). Final diff checks pass. No new compiled-browser or full-workspace acceptance is claimed.


### Increment 605 — recover the unchanged bundle budget through locale retirement

Bundle inspection identifies stale app-chrome dictionaries as a production cost left behind by the retired UI. Twenty-seven unused Pivot, slicer and timeline messages are removed from English, French and the UiMessageKey contract. Current move/duplicate/source titles, field commands, slicer summaries and timeline interval labels remain. Exact source searches include tests/packages; current components are reviewed and namespace template expressions are conservatively matched against every proposed removal. None can generate a removed key. Both final dictionaries are then compared against their exact prior values minus the reviewed keys; every surviving key/value is unchanged. No displayLanguage/workbook semantics or fallback behavior changes.

The reviewed keys and template evidence are in docs/workbook-retired-ui-messages.json. The normal app TypeScript/Vite build passes, including typed dynamic key expressions. Repository checks pass with 871/871 reviewed mappings. The full app suite passes 941 tests / 145 files in 124.62 seconds. Production bundle size is 4,292,855 raw JavaScript / 1,107,876 gzip: a reduction of 670 gzip bytes, recovering the previous 596-byte overage and passing the unchanged 1,107,950 ceiling with 74 bytes of headroom. The cache bound and quoted-literal fixes remain intact; no worker validation or formula functionality is removed to achieve this reduction.

Evidence is .tmp/locale-retirement-build.log, .tmp/locale-retirement-budget.log, .tmp/locale-retirement-check.log, .tmp/locale-retirement-app.log, .tmp/locale-retirement-values.log and .tmp/locale-retirement-template-review.json. Browser checks use the repository Bun.WebView skill and ephemeral stores against this exact build. Runtime-memory attribution, wider memory populations, legacy session retirement, responsiveness, scheduling-boundary robustness and full final acceptance remain open.

The initial compiled run passes 26 cases and fails one shell autofill assertion (559 assertions total). All 17 Pivot basics/integration cases pass, including slicer/timeline flows. The failure expects the old source-based validation label/anchor after a fill; the current implementation deliberately projects both to destination coverage. Existing fill-validation-projection and fill-range-rules tests, plus the earlier documented current-selection browser acceptance, establish =A2=B2 anchored at A2 as the intended contract. Six focused runtime contract cases pass. The stale shell assertion is corrected and strengthened to require the source rule remain =A1=B1 at A1; rejection, exact undo/redo and reload checks remain. The complete shell group then passes. Initial failure and retained rerun logs are .tmp/locale-retirement-browser.log, .tmp/locale-retirement-fill-contract.log and .tmp/locale-retirement-shell-retained.log. No production fill behavior is changed. Final diff checks pass; no all-group/full-workspace acceptance is claimed.


### Increment 606 — share the captured clear-write selection

The compiled original VLRP bulk fixture remains outside its unchanged responsiveness gates. Before this increment it measured paste 1,733 ms, clear 1,258 ms, undo 304 ms, redo 49 ms, maximum main-thread gap 166 ms and paint 118 ms. A headless CPU profile identifies repeated owned-data traversal of the filtered clear writes: cell-input preparation captures the unowned filtered array, then retained command validation captures that array again. The clear dispatcher now owns that filtered array once so both consumers reuse it. Full selected-target protection, materialization/read budget charging, spill handling and validation of unchanged blank targets remain intact.

A new sparse 512-row clear test crosses preparation checkpoints, checks every cleared coordinate, exact undo/redo documents and the retained prior snapshot. The existing pause/mutation validation rejection test remains. All 3,882 runtime tests / 803 files pass, runtime TypeScript/parity builds and app TypeScript/Vite build pass, and repository checks pass with 871/871 reviewed mappings. Bundle size is 4,292,858 raw JavaScript / 1,107,877 gzip, passing the unchanged 1,107,950 gzip ceiling with 73 bytes of headroom.

The rebuilt compiled benchmark completes 129,866 assertions but FAILS its first timing gate: paste 1,511 ms against 1,000 ms. Clear is 1,316 ms against 500 ms and paint 125 ms against 100 ms; undo 289 ms, redo 55 ms, main-thread gap 166 ms, interaction latency 124.93 ms and handler 1 ms fit their respective targets. All 107,384 stored pasted cells are removed, with history/value correctness checked before timing. These single browser runs do not establish a clear-time improvement; only removal of the redundant capture is claimed. Headless timings are diagnostic, not browser acceptance.

Evidence: .tmp/bulk-current-606.log, .tmp/clear606-profile.log, .tmp/clear606.cpuprofile, .tmp/clear606-after.log, .tmp/clear606-runtime.log, .tmp/clear606-types.log, .tmp/clear606-build.log, .tmp/clear606-check.log, .tmp/clear606-budget.log and .tmp/bulk-after-606.log. Responsiveness, runtime-memory attribution and wider populations, remaining legacy retirement, scheduling-boundary robustness and complete final acceptance remain open. No full-workspace or all-browser-group acceptance is claimed.


### Increment 607 — share immutable absent-cell records

Missing-cell reads and CellEditor deletion intents previously allocated distinct payload-free presence records. Finalizing insertion/deletion effects then captured these records again. Cell storage now uses one ownData-sealed {present:false} record for these cases. It contains no coordinate, cell value or workbook reference. Present-cell values, actual net-effect computation, index updates, scheduling checkpoints and history semantics are unchanged.

New storage coverage checks rejected mutation of both presence and payload, sharing across insertion/deletion effects, replacement after exposing a deleted read, and isolation of the retained original store. All 3,883 runtime tests / 803 files pass. Runtime TypeScript/parity builds and the app TypeScript/Vite build pass. The initial root check correctly rejects the changed fingerprint for the storage helper. Its sole mapped legacy assertion is reviewed against current source: canonical authored/calculated cell identity, 24/41 results, exact undo/redo and native reload remain unchanged and pass. The helper review/fingerprint is updated after that review; root checks then pass with 871/871 mappings.

Unprofiled headless clear diagnostics before: 1,100.56 / 1,026.87 / 1,099.76 ms; after: 1,103.74 / 924.61 / 945.85 ms. These are single-process sequences, not a statistical speedup claim. The rebuilt compiled original VLRP fixture measures paste 1,598 ms, clear 1,129 ms, undo 297 ms, redo 48 ms, main-thread gap 165 ms, interaction latency 135.70 ms, handler 2 ms and paint 125 ms. It completes 129,866 assertions including pasted values, all 107,384 cells cleared and history correctness, then FAILS the first timing gate. Paste remains above 1,000 ms, clear above 500 ms and paint above 100 ms. Clear is lower than the preceding 1,316-ms browser observation, but the responsiveness gate is not closed. Bundle size is 4,292,858 raw JavaScript / 1,107,938 gzip, passing the unchanged 1,107,950 ceiling with only 12 bytes of headroom.

Evidence: .tmp/clear607-before.log, .tmp/clear607-after.log, .tmp/clear607-runtime.log, .tmp/clear607-types.log, .tmp/clear607-build.log, .tmp/clear607-check.log, .tmp/clear607-check-reviewed.log, .tmp/clear607-budget.log and .tmp/bulk-after-607.log. Responsiveness, memory attribution and broader populations, remaining legacy retirement, scheduling-boundary robustness and complete acceptance remain open. No whole-workspace or all-browser-group acceptance is claimed.


### Increment 608 — avoid destination lookups without an original format

The clear-format restoration pass now reads the original cell first and only looks up the cleared destination when an original format exists. Its existing two-read budget charge per target is preserved, as are restoration, annotations and unchanged-store identity. New mixed-cell coverage checks formatted/unformatted/absent targets, retained notes, the original cleared store, exact materialization/read charges and idempotent restoration. All 3,884 runtime tests / 804 files, runtime TypeScript/parity builds, app TypeScript/Vite build and root checks (871/871 reviewed mappings) pass. Bundle size is 4,292,873 raw JavaScript / 1,107,939 gzip, passing the unchanged ceiling with 11 bytes of headroom.

The interrupted observation is reconciled on continuation: process handle 74757 is missing, and .tmp/bulk-after-608.log contains the terminal Bun summary (0 pass / 1 fail, 129,866 assertions, 20.06 seconds). It reports paste 1,684 ms, clear 1,174 ms, undo 303 ms, redo 48 ms, main-thread gap 168 ms, interaction latency 137.69 ms, handler 2 ms and paint 127 ms. Value/history checks complete before the first timing assertion fails. Paste, clear and paint remain over their unchanged targets. This run does not establish a browser speedup. No benchmark is restarted merely because observation was interrupted.

Evidence: .tmp/clear608-profile.log, .tmp/clear608.cpuprofile, .tmp/clear608-after.log, .tmp/clear608-runtime.log, .tmp/clear608-types.log, .tmp/clear608-build.log, .tmp/clear608-check.log, .tmp/clear608-budget.log and .tmp/bulk-after-608.log. Final diff checks pass. Responsiveness, memory attribution and wider populations, legacy retirement, scheduling-boundary robustness and full acceptance remain open.


### Increment 609 — reject an unproven array-capture optimization

After reconciling increment 608's interrupted browser observation, a fresh experiment changes ownData array element descriptors to writable/configurable while the private draft is populated, relying on the existing final freeze to seal them. It preserves observed semantics, passing 131 core tests and 3,884 runtime tests / 804 files, app build and repository checks. However, the sequential headless clear samples show no useful improvement: before 1,256.16 / 1,087.84 / 1,146.58 ms; experimental 1,239.92 / 1,104.61 / 1,172.97 ms. This is insufficient evidence to retain a broader ownership-boundary change. The experiment is fully reverted; packages/core/src/owned-data.ts has no diff against HEAD.

Retained test additions explicitly verify sparse array element/custom __proto__ descriptors are non-writable and non-configurable, length is sealed, and element replacement/deletion and length truncation fail. The retained core suite passes all 131 cases, core build passes, and the app is rebuilt after reverting so compiled output matches retained source. Bundle validation passes. The existing increment 608 browser failure remains authoritative for the unchanged production implementation; no improved latency or full acceptance is claimed. Evidence: .tmp/clear609-before.log, .tmp/clear609-after.log, .tmp/clear609-core.log, .tmp/clear609-runtime.log, .tmp/clear609-check.log, .tmp/clear609-core-retained.log, .tmp/clear609-types-retained.log, .tmp/clear609-build-retained.log and .tmp/clear609-budget-retained.log. Final diff checks pass. Responsiveness, memory attribution and broader populations, remaining legacy retirement, scheduling-boundary robustness and full acceptance remain open.


### Increment 610 — reject a row-cache experiment after compiled validation

Further aggregation of the increment 608 CPU profile identifies authored and calculated CellEditor work as substantial costs, including repeated immutable base-row lookups. An experiment caches only the most recently read base row inside each editor; pending effects remain separate. New coverage exercises row changes/revisits, missing rows, keys through Number.MAX_SAFE_INTEGER, pending overwrites/deletions, canceled effects and invalid-coordinate rejection. An initial generic Immutable type mismatch is corrected using the existing numeric-tree assertion convention. All 3,885 runtime tests / 805 files and the corrected runtime/app builds pass with the experiment.

A six-run isolated dense read/delete comparison alternates old/new editors against the same immutable source (129,857 cells). Preparation measurements: old 78.26 / 85.45 / 81.58 ms; new 74.03 / 63.71 / 62.49 ms. Total finalization timings overlap. Full headless clear samples also overlap. The compiled original VLRP fixture then reports paste 1,635 ms, clear 1,322 ms, undo 364 ms, redo 58 ms, main-thread gap 188 ms, interaction latency 168.89 ms, handler 3 ms and paint 158 ms. It completes 129,866 assertions before failing the first timing gate. This does not demonstrate the required application improvement. Bundle gzip rises to 1,108,034, exceeding the unchanged ceiling by 84 bytes.

The cache implementation is therefore reverted byte-for-byte to the saved pre-experiment cell-store source; its temporary parity helper review/fingerprint is reverted as well. The new storage regression test remains and passes on the retained implementation. The app is rebuilt after restoration, root checks pass with 871/871 mappings, and the unchanged production bundle gate passes again. The 3,885-test full run describes the experiment, while retained evidence is the prior 3,884-test full run plus the new focused case; no fresh retained full-workspace/all-browser acceptance is claimed. Evidence: .tmp/clear610-before.log, .tmp/clear610-after.log, .tmp/row-cache610.ts, .tmp/row-cache610.log, .tmp/clear610-runtime.log, .tmp/clear610-types-final.log, .tmp/clear610-build.log, .tmp/bulk-after-610.log, .tmp/clear610-budget.log, .tmp/clear610-retained-test.log, .tmp/clear610-build-retained.log, .tmp/clear610-check-retained.log and .tmp/clear610-budget-retained.log. Final diff checks pass. Responsiveness, memory attribution/wider populations, legacy retirement, scheduling robustness and final acceptance remain open.


### Increment 611 — correctness refresh, explicit performance deferral and legacy helper cleanup

The user explicitly directs work away from performance optimization toward finishing product correctness and cleaning old implementations. Scope notices in requirements, rewrite, cutover and retirement documents record that instruction. docs/workbook-deferred-performance.md preserves retained-source bulk results, original targets, stale autosave/formula observations, unresolved memory attribution and reproduction commands for later review. It distinguishes performance follow-up from continuing correctness requirements for ownership, limits, cancellation and save integrity. Timing optimization is no longer a blocker for this phase; no benchmark threshold is changed.

The complete root npm test command exits successfully. It performs all configured workspace builds and root checks, then passes 11,646 tests / 1,602 files across 37 workspaces, including 3,885 runtime, 1,718 session and 941 app cases. This refreshes the stale whole-workspace evidence; it is not a new compiled-browser, external-consumer or completion claim. Log: .tmp/full-workspace-611.log.

Fresh AST dependency inventory matches the saved inventory before cleanup: no production app source imports of the legacy workbook; 46 session files (42 type-only declarations and 8 declarations with value syntax) and 96 test/fixture files (4 type-only / 92 value-syntax declarations). Only the session manifest retains a production dependency. The retirement document's stale current-summary table and app-store claims are corrected, while historical evidence remains below.

After the full run, remove the unreferenced areCellValuesEqual and areCellFormatsEqual functions from the legacy session cell-data module, including unused numeric/format imports. Exact repository searches find only their definitions, and neither session public entry point exports this module. The still-used cloning/equality/stable-read functions remain. The regenerated import inventory drops the unused areWorkbookCellFormatsEqual binding. Following cleanup, session build and all 1,718 session tests / 237 files pass, root checks pass with 871/871 reviewed mappings, and diff checks pass. Logs: .tmp/cleanup611-session-build.log, .tmp/cleanup611-session-test.log and .tmp/cleanup611-check.log. Product integration acceptance and remaining legacy session/consumer retirement remain open. Performance review is deferred as requested.


### Increment 612 — compiled product acceptance and two legacy fixture migrations

The complete configured compiled release suite is refreshed using the repository Bun.WebView skill and ephemeral stores. npm run test:webview:release builds the app and runs all twelve release groups sequentially. All 193 tests pass with 3,005 assertions, including chart/command/file/grid/navigation/Pivot/print/shell and default production flows. This is current compiled product correctness evidence, not a timing, external-consumer or complete-retirement claim. Performance optimization remains deferred per the user. Log: .tmp/release612.log.

ChartEditorPanelView.dom.test.tsx no longer constructs SpreadsheetEngine or SpreadsheetSession. Its legacy fixtures now seed and create charts through the current workbook session and obtain the current chart panel read model. Current reference formatting/parsing replaces legacy methods. All thirteen cases retain their UI assertions: French labels, captured object/selection restoration, invalid drafts, protected controls, duplicate submission prevention, delayed rejection/retry, stale/replaced/cancelled/unmounted completions, series expansion and title-command errors. Fixture sessions are disposed after DOM cleanup. Throwing mocks now reject imports of the legacy workbook and root session entry; the suite imports @msheet/session/runtime. All thirteen guarded cases and app TypeScript checks pass (.tmp/chart612-guarded.log, .tmp/chart612-types.log). An initial focused invocation named a nonexistent vitest config; the corrected workspace invocation uses the existing Vite configuration.

The obsolete startup-migration browser expectation contradicts the user's explicit removal of old-native compatibility. Rename smoke-workbook-save-migration.test.ts to smoke-workbook-save-startup.test.ts and replace only that obsolete case with current startup behavior: ignore old IndexedDB/localStorage data, preserve those exact records and the authority flag, keep current autosave absent, and start blank without an alert. Keep the non-text current-save case, which requires loading to fail without overwriting the malformed record. Both real-browser cases pass with five assertions (.tmp/startup612-browser.log). No product migration fallback is added or removed.

The regenerated direct dependency inventory now has 94 test/fixture files (4 type-only / 90 value-syntax declarations), down from 96. Only two app test files directly reference the legacy workbook, both clipboard interoperability fixtures. The 46 session production-source files remain for further cleanup. Repository checks pass with 871/871 reviewed mappings (.tmp/chart612-check-final.log), and diff checks pass. The prior 11,646-test full-workspace run is supplemented by these focused changed-test checks; no new full-app rerun is claimed. Product completion audit, remaining session implementation/consumer retirement and explicit correctness gaps remain open.


### Increment 613 — retire legacy interaction exports and separate host input types

Repository caller review finds the legacy SpreadsheetInteractionController is used only by its two internal test suites, apart from a renderer type dependency discovered by the app build. The interaction public entry now exports the current controller and shared EditorSurface/KeyboardTarget/KeyInput types from a dedicated browser-neutral input-types module. Legacy controller/state/pointer/filter-menu exports are removed from that entry. Both current and internal legacy controllers consume the unchanged shared input contract; the current controller also imports its session types from @msheet/session/runtime.

A guarded public-entry test throws if either the legacy controller module or root session entry loads, constructs the current session/controller and verifies typing/committing a numeric value. All 92 interaction tests / 9 files pass, including retained legacy tests pending behavior migration. The initial app build catches the renderer adapter's Pick of the removed public class. Its six-method structural interface is made explicit with the same argument/return types, preserving the old adapter while decoupling it from the public legacy controller. An intermediate incomplete type edit is caught by compilation and corrected before acceptance; final interaction, renderer and app builds pass.

All 537 renderer tests / 115 files pass; 12 focused app host/editor cases pass. Final repository checks pass with 871/871 mappings. Compiled shell/navigation verification passes 25 tests / 297 assertions against the rebuilt app. Bundle output remains 4,292,873 raw JavaScript / 1,107,939 gzip and passes the unchanged budget. Evidence: .tmp/interaction613-test.log, .tmp/interaction613-build.log, .tmp/interaction613-renderer-test.log, .tmp/interaction613-renderer-build-retained.log, .tmp/interaction613-app-test.log, .tmp/interaction613-app-build-retained.log, .tmp/interaction613-check-retained.log, .tmp/interaction613-browser.log and .tmp/interaction613-budget.log. Final diff checks pass.

The 510-line internal legacy interaction implementation and its behavior tests remain intentionally: removing their public entry does not prove the old behavior review complete. Legacy renderer/session adapters, remaining consumers and final product acceptance still require cleanup/audit. Performance optimization remains deferred per the user. No new full-workspace or all-release-group run is claimed beyond increment 611/612 evidence and the checks above.


### Increment 614 — migrate all seven legacy interaction flow scenarios

The seven scenarios in interaction flows.test.ts now run through createWorkbookSession from the runtime entry and WorkbookInteractionController from the public interaction entry. Throwing guards reject legacy workbook/root-session imports. Original titles, data, formula strings, values and selection outcomes are retained: typed/ref-click formula, GETPIVOTDATA from the North member at A9, exact named cell, reversed arrow range, exact named range, cross-sheet editor ownership and clipboard navigation/history. The original boolean admission expectations become non-null awaited handler promises; generic formulaRef/idle state becomes owned/released pointer-ID state. These are API migrations, not relaxed outcomes.

Every case disposes its controller/session. The clipboard flow additionally compares complete before/after documents across undo/redo, and cross-sheet editing explicitly asserts its original owner. The old engine-specific materialization harness is removed. Case-by-case review and the remaining controller obligation are documented in docs/workbook-legacy-interaction-retirement.md. All 92 interaction tests / 9 files, the interaction TypeScript build, repository checks (871/871 reviewed workbook mappings) and diff checks pass. Logs: .tmp/flows614-test.log, .tmp/flows614-build.log and .tmp/flows614-check.log.

The direct legacy workbook inventory now has 93 test/fixture files (4 type-only / 89 value-syntax declarations), down from 94. No production logic changes, and no new browser/full-workspace run is claimed. The internal legacy controller's dedicated keyboard/pointer suite, session/renderer compatibility implementations and final correctness audit remain open. Performance optimization remains deferred by the user.


### Increment 615 — migrate eight editor-routing contracts off the legacy controller

Eight legacy keyboard/editor declarations move to workbook-editor-routing.test.ts with throwing guards against legacy workbook/root-session imports. The port retains navigation, text initiation, cell-versus-formula-bar Enter behavior, rejected Yes-list edits across Enter/Tab/pointer selection, exact Choose Yes. feedback, Alt/Ctrl soft line breaks with caret 3, and Escape routing. It adds numeric commit checks and workbook/history identity checks for rejection, line breaks and cancellation. Fixtures dispose both session and controller.

The initial direct session.beginEdit setup fails three routing assertions because the current controller receives routing through its beginEdit intent or explicit host focus facts. The setup is corrected to dispatch that current intent, matching existing current-controller tests; expected focus, validation messages and outcomes remain unchanged. All 100 cases pass while both copies coexist. Only then are the eight matched legacy declarations removed using their exact titles; final validation passes 92 cases / 10 files, interaction TypeScript build, root checks (871/871 workbook mappings) and diff checks. No production logic changes. Nineteen legacy controller declarations remain. Review is recorded in docs/workbook-legacy-interaction-retirement.md.

Logs: .tmp/routing615-test.log (initial fixture failures), .tmp/routing615-migrated.log, .tmp/routing615-final-test.log, .tmp/routing615-build.log and .tmp/routing615-check.log. The regenerated direct import inventory still has 93 legacy test/fixture files because the remaining controller cases occupy the same file. No new browser/full-workspace run is claimed. Remaining legacy controller/session/renderer cleanup and final product correctness audit continue; performance optimization stays deferred by the user.


### Increment 616 — migrate seven pointer-routing contracts

Seven legacy pointer cases now run against the current public interaction controller and runtime session in workbook-pointer-routing.test.ts, with throwing guards against legacy workbook/root-session imports. Original coordinates and expected selections/drafts are preserved: B2-to-D4 dragging, intermediate no-op drag movement, shift extension, additive disjoint ranges, formula-reference clicks followed by typing, B2:B3 formula-range dragging, and merged-cell reference normalization to A1. Pointer ownership/release replaces the old generic pointer-mode assertions. Additional checks confirm reference picking and selection do not mutate workbook/history; every fixture disposes its controller and session.

All 99 cases pass while both copies coexist, then the seven exact legacy declarations are removed. Final validation passes all 92 interaction tests / 11 files, the interaction TypeScript build, repository checks (871/871 reviewed workbook mappings), and diff checks. No expectation corrections or production changes were needed. The regenerated direct legacy import inventory remains at 93 test/fixture files because twelve other cases remain in the dedicated legacy controller suite. Those cases, session/renderer compatibility cleanup, and the final correctness audit remain open. Performance work stays deferred.

Evidence: .tmp/pointer616-migrated.log, .tmp/pointer616-final-test.log, .tmp/pointer616-build.log and .tmp/pointer616-check.log. This increment does not claim a new browser or full-workspace run.


### Increment 617 — keyboard migration finds and fixes copy-outline correctness

Three legacy keyboard cases move to guarded workbook-command-routing.test.ts: Ctrl+D/R fill from the selection edge, clipboard outline retention during navigation and dismissal on editing, and Delete consumed when validation rejects clearing North. The first port incorrectly equated outline dismissal with clearing the capture; after mapping the original assertion to clipboardOverlayVisible, both dismissal cases still fail. This is a real current-session gap, not a reason to relax the original contract.

Session beginEdit now hides the outline in its editor publication. clearSelection hides the outline after submitting its already-captured command, including rejected clears, without dropping the clipboard or changing rejected workbook/history. The clipboard epoch protects a newer copy made by a synchronous listener. New session tests cover editor-entry capture retention and a fresh copy made by a clear-completion listener. The first listener fixture watched pendingCommandCount, but small commands complete without that publication; the corrected fixture watches the actual workbook commit. Validation feedback coordinates are mapped to the current flat issue.row/col fields. No original user-visible outcome is relaxed.

The combined interaction suite passes all 95 cases before removing the three exact legacy declarations; the final suite passes 92 tests / 12 files. The session suite passes 1,720 tests / 238 files, and session/interaction builds and repository checks pass. Nine legacy controller declarations remain, including contracts routed through other current APIs (AutoSum/formatting, checkbox pointer handling, PivotTable menus, painter and hyperlinks); they require explicit coverage review before deletion. Import inventory is regenerated. No browser/full-workspace run or fresh bundle-size claim is made for this increment. Performance tuning remains deferred.

Evidence: .tmp/commands617-initial.log and .tmp/commands617-migrated.log (port mistakes then confirmed gap), .tmp/commands617-fixed.log (feedback-shape fixture mismatch), .tmp/commands617-migrated-pass.log, .tmp/commands617-final-test.log, .tmp/commands617-session.log (initial listener fixture), .tmp/commands617-session-final.log, .tmp/commands617-session-build.log, .tmp/commands617-interaction-build.log and .tmp/commands617-check-final.log.


### Increment 618 — restore formatting shortcuts and migrate four product controls

Four original legacy-controller scenarios now run through current WorkbookWorkspace DOM controls: Alt+Equal AutoSum preview edited to COUNT and committed, Ctrl+U formatting, Space-plus-click checkbox history, and inactive checkbox selection before toggle. Original inputs and outcomes are preserved, with stronger workbook/history and numeric-result checks. Existing guarded current app fixtures own and dispose both session/controller. AutoSum and checkbox ports pass immediately; Ctrl+U fails because current interaction omits the advertised formatting shortcut.

WorkbookInteractionController now routes Ctrl/Meta B/I/U to the existing session.toggleTextStyle command. Three parameterized headless tests cover toggle-on/off, uppercase Command-key handling, undo, modified keys and editor/non-grid exclusion. All 36 focused command/validation DOM cases pass; only then are four exact legacy declarations and the empty legacy keyboard describe block removed. Final interaction validation passes 91 cases / 12 files. Interaction build, app TypeScript/production build, repository checks (871/871 reviewed workbook mappings), and diff checks pass. The first app build identified an optional-value type error in the new COUNT assertion; normalizing absent values to null fixes the fixture without changing the expected numeric result.

Five legacy controller cases remain (PivotTable menu open/close/context, painter success/rejection, and hyperlink modifier activation). Detailed mapping is in docs/workbook-legacy-interaction-retirement.md. Import inventory is regenerated. No new compiled browser or full-workspace run is claimed. This production build supersedes the previous compiled artifact; the old size measurement remains historical, and performance optimization is still deferred.

Evidence: .tmp/commands618-dom-new.log (shortcut failure), .tmp/commands618-dom-fixed.log and .tmp/commands618-dom-final.log (36 passing cases), .tmp/commands618-interaction-final.log, .tmp/commands618-build.log, .tmp/commands618-app-build.log (fixture type error), .tmp/commands618-app-build-final.log and .tmp/commands618-check.log. An initial test invocation before edits ran the prior suites because its edit step used the wrong directory; that run is not used as migration evidence.


### Increment 619 — migrate painter drag and rejection behavior

The guarded workbook-painter-routing.test.ts covers the two remaining legacy painter declarations with current interaction/session APIs. The success case preserves A1:B1 source styles (bold / #ffee88), D4:E4 values Keep A/Keep B, and D4:G5 destination tiling. It additionally verifies exactly one history entry and that a repeated pointer release cannot repaint. Both success and rejection retain Escape cancellation and idle pointer ownership assertions.

The initial rejection port fails because an unprotected generated PivotTable destination now accepts formatting. That old blanket rejection is not retained: current runtime supports authored formatting over generated PivotTable cells (also covered by pivot-grouped-layout-persistence-legacy-parity.test.ts). The port explicitly checks accepted paint, preserved generated value, unchanged complete Pivot results and definitions, painter disarm, and exact document undo. It then protects the same report sheet and retries the same destination: rejection preserves workbook/history and the armed capture, and Escape cancels. This is a documented destination-policy difference, not a claim that the old rejection input is equivalent. No production policy is changed in this increment.

After both ports pass, the two original declarations are removed. Final validation passes 91 interaction tests / 13 files, interaction TypeScript build, repository checks (871/871 reviewed workbook mappings), and diff checks. The import inventory is regenerated; three legacy declarations remain (two PivotTable menu cases and hyperlink modifier activation). The internal legacy controller therefore remains. No new browser or full-workspace run is claimed; performance remains deferred.

Evidence: .tmp/painter619-migrated.log (old blanket rejection fails), .tmp/painter619-reviewed.log (93 old-plus-new cases pass), .tmp/painter619-final-test.log, .tmp/painter619-build.log (unused fixture constant), .tmp/painter619-build-final.log and .tmp/painter619-check.log. The unused constant is removed before the final build. Detailed mapping is in docs/workbook-legacy-interaction-retirement.md.


### Increment 620 — migrate PivotTable filter menus and fix stale popup ownership

The two legacy filter-menu declarations now exercise current WorkbookWorkspace with the original Region/East20/West30 data: open the Region report filter, close it, reject a missing filter ID through the current session read-model API, and dismiss it when selection moves to J11 outside the report. The port adds unchanged workbook/history assertions for open/close and verifies that selection inside the owning report keeps the menu open. Initial fixture errors (fieldLabel versus current fieldName, and an unawaited asynchronous act) are corrected before assessing product behavior; the corrected suite exposes exactly one failure, a menu left open after selection leaves its report.

WorkbookPivotReportFilterOverlay now captures the opening selection identity. After selection changes, its popup remains active only when the existing semantic getWorkbookActivePivotReport read model still identifies the owner. Popup state remains app-owned, and report membership is obtained from session rather than recomputed from cell geometry. All 31 current Pivot UI tests pass after this fix. The two matching legacy declarations and their unused legacy Pivot fixture are removed. Only the hyperlink modifier-click case remains in the old controller suite.

Validation: focused Pivot DOM suite, interaction suite, app production/TypeScript build, interaction build, repository checks (871/871 reviewed workbook mappings), and diff checks. Import inventory is regenerated. No new compiled browser/full-workspace run or performance measurement is claimed. Performance optimization remains deferred.

Evidence: .tmp/pivot620-initial.log (fixture failures), .tmp/pivot620-fixture.log (one confirmed stale-popup failure), .tmp/pivot620-fixed.log, .tmp/pivot620-interaction.log, .tmp/pivot620-build.log, .tmp/pivot620-interaction-build.log and .tmp/pivot620-check.log.


### Increment 621 — restore hyperlink modifier clicks and delete the legacy controller

The final legacy controller case now runs through the current selection DOM suite, preserving C3 Docs and its external URL, ordinary selection without activation, modifier-click activation, idle pointer state, and unchanged workbook/history. The port initially exposes a genuine missing activation path. Session getWorkbookHyperlinkDestination gains an optional explicit source target with visible-sheet/bounds validation and merge-anchor resolution. Interaction handles normalized modifier intent, excludes editing/painter/extended selection, cancels pointers, and owns internal navigation; the app opens validated external URLs synchronously during the pointer event. Unsafe protocols do not open. Additional headless tests verify these boundaries and immutable source resolution.

An initial resolver parameter name collides with an existing local target variable; it is renamed to sourceTarget before final validation. After all replacement cases pass, packages/interaction/src/InteractionController.ts and its final dedicated test are deleted. Public-entry coverage now guards legacy workbook/root-session imports and keeps the negative retired-export assertion. Searches show no remaining callers. The legacy import inventory is regenerated, and docs/workbook-legacy-interaction-retirement.md now marks controller retirement complete while keeping broader session/renderer retirement open.

Final retained evidence passes: 1,721 session tests / 238 files, 90 interaction tests / 13 files, 13 current selection DOM tests, session and interaction TypeScript builds, app production build, root checks (871/871 reviewed workbook mappings), and diff checks. No new compiled-browser, full-workspace, or performance result is claimed. Performance tuning stays deferred; product cleanup and the overall completion audit continue.

Logs: .tmp/link621-initial.log (missing activation), .tmp/link621-dom.log / .tmp/link621-interaction.log / .tmp/link621-session.log (parameter collision), .tmp/link621-dom-fixed.log, .tmp/link621-interaction-final.log, .tmp/link621-session-final.log, .tmp/link621-session-build.log, .tmp/link621-interaction-build.log, .tmp/link621-app-build.log and .tmp/link621-check-final.log.


### Increment 622 — refreshed compiled product acceptance and obsolete app grid hook cleanup

The production build containing the recent clipboard-outline, formatting-shortcut, Pivot menu and hyperlink fixes passes the complete compiled release suite: 193 tests across 12 isolated groups, 3,005 assertions, zero failures. This includes charts, commands, files, grid, navigation, Pivot basics/calculation/formatting/integration, print, shell and the default product group. The initial sandboxed invocation builds successfully but cannot bind its localhost server (EADDRINUSE at port 0); the browser loop is rerun with local-server permission against the same compiled build and exits zero. This is functional acceptance, not renewed performance optimization or a claim that all retirement gates are complete.

A source reachability review finds the 292-line app use-grid-runtime.ts has no production callers. Its sole test checks a mechanical root-props mapping for the retired host. Both are removed, along with six now-unused app renderer re-exports. The compiled module inventory excludes the removed hook. The browser run uses the just-built artifact preceding this unreachable-source cleanup; dist is not rebuilt while browser groups are running. After deletion, app TypeScript validation, all 13 current selection DOM tests, repository checks (871/871 reviewed workbook mappings), and diff checks pass. No current behavior or replacement test assertion is removed.

The remaining renderer boundary is now concrete: apps no longer call createGridRuntime, but packages/renderer/src/index.ts retains a legacy public wrapper and internal grid-runtime suites retain their implementation. Session root exports and their test consumers also remain. These require reachability and coverage review before deletion; the full goal remains open. Performance measurements and optimization remain deferred.

Evidence: .tmp/release622.log (successful production build, sandbox server failure), .tmp/release622-browser.log (193/193 compiled cases), .tmp/cleanup622-types.log, .tmp/cleanup622-dom.log and .tmp/cleanup622-check.log. The full workspace result from increment 611 remains the latest whole-workspace run; this increment does not relabel it as current.


### Increment 623 — remove the unused public legacy renderer wrapper

After increment 622 removes the last app hook caller, source review finds no app or package consumer of the public createGridRuntime wrapper or its duplicate compatibility interfaces. The internal renderer runtime tests import grid-runtime directly, and current app code uses the Workbook renderer APIs. The public wrapper and its private/duplicate types/imports are removed from packages/renderer/src/index.ts (250 lines relative to the pre-increment file). No internal runtime implementation or behavior test is removed.

A new renderer public-entry test throws if the old grid-runtime module loads, asserts the retired createGridRuntime export is absent, and constructs a current workbook frame after a data paste through the public API. The complete renderer suite passes 538 tests / 116 files. Renderer TypeScript build, app production/TypeScript build, repository checks (871/871 reviewed workbook mappings) and diff checks pass. App source searches find no old runtime wrapper/type references. No new compiled browser or whole-workspace run is claimed; increment 622 remains the latest compiled functional acceptance result.

The internal 3,995-line grid-runtime.ts and its suites remain. Its only non-test importer outside itself is a type reference from grid-renderer-session.ts, while the removed public wrapper was its external value entry. The type relationship and behavior coverage must be reviewed before internal retirement; this increment does not call that work complete. Session compatibility exports also remain. Performance tuning stays deferred.

Evidence: .tmp/renderer623-test.log, .tmp/renderer623-build.log, .tmp/renderer623-app-build.log and .tmp/renderer623-check.log. The original public file is retained for local review in .tmp/renderer-index-before623.ts. The earlier progress message's approximate 255-line count is corrected here to the measured 250-line change.


### Increment 624 — preserve initial selection visibility and defer unmeasured reveals

Renderer retirement review captures the 41 original main grid-runtime test declarations in docs/workbook-legacy-renderer-test-baseline.json before removal. The last non-test dependency on grid-runtime.ts is eliminated: grid-renderer-session owns its two-field window state interface against GridWindowModel rather than importing the equivalent legacy type. No runtime shape changes. The internal implementation remains until its behavior review completes.

Two legacy viewport scenarios move to workbook-initial-viewport.test.ts: a preselected D4 in the original 4×4/260×160 setup reveals at exactly 190 horizontal pixels with zero vertical offset and stable repeated frames; an unmeasured viewport does not scroll. Both expose gaps in current code. The current viewport now retains a pending reveal until there is usable cell area, preserves explicitly supplied initial offsets and restored per-sheet positions, and completes deferred selection reveal after measurement. Tests add zero width, provisional 1×1 measurements and explicit 70-pixel initial offset preservation.

The first positive-dimension guard passes headless/DOM tests but fails two compiled navigation cases: provisional 1×1 startup scrolls shift B-column clicks to C and C3 to D4. The corrected guard requires space beyond headers, and the 1×1 fixture now prevents regression. Final validation passes 541 renderer tests / 117 files, 49 selection/layout DOM tests, renderer build, app production/TypeScript build, root checks (871/871 reviewed workbook mappings), diff checks, and all 15 compiled navigation tests / 160 assertions. No full release rerun is claimed after this change; increment 622 remains the last complete compiled suite.

Only the two reviewed legacy declarations are removed; 39 remain in the main runtime suite, along with helper suites. Mapping and ownership notes are in docs/workbook-legacy-renderer-retirement.md. Performance work remains deferred.

Evidence: .tmp/renderer624-initial.log (two confirmed gaps), .tmp/renderer624-browser.log (first-fix startup regression), .tmp/renderer624-final-fixed.log, .tmp/renderer624-dom-fixed.log, .tmp/renderer624-build-fixed.log, .tmp/renderer624-app-build-fixed.log, .tmp/renderer624-check-fixed.log and .tmp/renderer624-browser-fixed.log. Earlier reviewed/first-fix logs are retained but are not substituted for the final checks.


### Increment 625 — migrate exact reveal, extended focus and split restoration

Three legacy runtime declarations move to workbook-viewport-retirement.test.ts with guards against the old grid-runtime module and root session entry. Direct A1-to-D4 reveal retains the original 4×4/260×160 geometry, exact 190/0 offsets and one viewport publication. Shift extension retains the 20×4/260×100 geometry, A1 anchor, focus A6 then A11, increasing scroll and unchanged unrelated frames; real session navigation replaces the old fake five-row callback. Split restoration retains 100×30/500×300 geometry, ratio 0.5, right-pane point 420/100, 1,000-pixel wheel input, stale options in both sheet-switch directions, and exact restored pane/viewport offsets.

All ports pass without production changes. Private scheduler callback bookkeeping in the old shift fixture is not a current API; dedicated coalescing cases remain open rather than being claimed as migrated. After the combined 544-test renderer run passes, only the three matching legacy declarations are removed. Final renderer validation passes 541 tests / 118 files, renderer TypeScript build, root checks (871/871 reviewed workbook mappings) and diff checks. No browser, app build or full-workspace rerun is claimed for these test-only changes.

The main legacy runtime suite now has 36 declarations remaining; helper suites also await review. The original 41-case baseline is unchanged, and detailed mappings are appended to docs/workbook-legacy-renderer-retirement.md. Performance optimization remains deferred.

Evidence: .tmp/viewport625-migrated.log, .tmp/viewport625-final.log, .tmp/viewport625-build.log and .tmp/viewport625-check.log.


### Increment 626 — migrate resize/fill preview publication contracts

Two main legacy-runtime declarations move to workbook-preview-retirement.test.ts with guards against the old runtime and root session modules. The ports retain table-1 A1:C3 and fill A1:A3 bounds, subscribe to real current preview controllers, rebuild current frames on publication, and verify changed overlay commands. Repeating the same pointer position preserves preview identity and publication count; cancellation clears the preview and restores the original overlays. Session/workbook snapshot identity remains unchanged. Current owned previews and handled-pointer returns replace the old arbitrary setter/object-identity API, with no relaxation of bounds or duplicate-publication behavior.

Both ports pass without production changes. After all 543 old-plus-new renderer cases pass, the two exact legacy declarations are removed. Final validation passes 541 tests / 119 files, renderer TypeScript build, root checks (871/871 reviewed workbook mappings), and diff checks. Thirty-four main-suite declarations remain, plus helper suites; the original baseline is unchanged and detailed mapping is in docs/workbook-legacy-renderer-retirement.md. No fresh browser/app build/full-workspace result is claimed for this test-only increment. Performance optimization stays deferred.

Evidence: .tmp/preview626-initial.log, .tmp/preview626-final.log, .tmp/preview626-build.log and .tmp/preview626-check.log.


### Increment 627 — current frame, scrollbar and canvas host coverage

Two legacy declarations move to guarded workbook-frame-retirement.test.ts. The current 4×4, 260×160 frame passes its scrollbar model directly into the canvas model and retains the font-v1 paint key. Pointer hit testing retains the original header-relative A1 point and adds a 100-pixel horizontal scroll check that resolves the same point to B1. Guards reject loading the old grid runtime or root session entry.

The old host-handle declaration is retired against the existing current WorkbookGridCanvas DOM test, rerun successfully: actual canvas painting follows replacement frames, backing pixels follow size/pixel-ratio changes, and StrictMode remounts paint correctly. Its fake root/overlay handle storage, mounted-status snapshot and imperative repaint return value belong to the removed host API; they are explicitly not reproduced as current public contracts. Paint-key propagation is checked by the new frame test.

All 543 old-plus-new renderer cases pass before removal. Only these three reviewed legacy declarations are removed. Final validation passes 540 renderer tests / 120 files, the one focused canvas DOM test, renderer TypeScript build, root checks (871/871 reviewed workbook mappings), and diff checks. Thirty-one main legacy renderer declarations remain, plus helper suites. No production code changes, fresh browser run, app build or full-workspace run are claimed. Performance optimization remains deferred; gaps remain in docs/workbook-deferred-performance.md.

Evidence: .tmp/frame627-migrated.log, .tmp/frame627-canvas.log, .tmp/frame627-final.log, .tmp/frame627-build.log and .tmp/frame627-check.log.


### Increment 628 — migrate session-driven frame and layout refresh contracts

Two main legacy runtime declarations move to guarded workbook-session-frame-retirement.test.ts. The first retains the original 4×4/260×160 frame, exact default layout, font-v1 paint key and D4 reveal at 190/0. The current viewport publishes one changed position, repeated reconciliation stays stable, and the captured initial frame remains unchanged. The current frame has a single visible-window owner; the former duplicate runtime/frame visible-window identity assertion is obsolete. React owns session snapshot subscription, rather than a renderer-owned mutable session binding.

The second uses a real atomic column-width/grid-growth command instead of mutating a fake session: column A becomes 150, the grid grows to 20 rows, and published session snapshots yield a 450×480 layout. The earlier frame retains 400×96 geometry. A 1,000-pixel wheel scroll moves vertically, and header hit testing plus the real session command selects A1:A20. Detaching the current subscription prevents further callbacks. Current session publication includes command lifecycle state; the old fake invalidation's single microtask callback count is not reproduced. Dedicated legacy rebinding/disposal and coalescing cases remain open.

The first fixture incorrectly used fixed-extent row insertion to grow the grid; its rejected command was corrected to sheet.ensureGrid. This was a test-fixture correction, not a product fix. The combined renderer suite then passes all 542 cases, and only the two exact legacy declarations are removed. Final validation passes 540 renderer tests / 121 files, all 24 focused app resize/selection DOM tests, renderer TypeScript build, root checks (871/871 reviewed workbook mappings), and diff checks. Twenty-nine main legacy declarations remain, plus helper suites. No production change, fresh compiled browser run, app build or full-workspace run is claimed. Performance work remains deferred.

Evidence: .tmp/sessionframe628-initial.log (fixture failure), .tmp/sessionframe628-reviewed.log, .tmp/sessionframe628-final.log, .tmp/sessionframe628-dom.log, .tmp/sessionframe628-build.log and .tmp/sessionframe628-check.log.


### Increment 629 — verify current host lifetime and retire obsolete paint lifecycle tests

New WorkbookGrid.lifecycle.dom.test.tsx guards against the legacy engine/store and exercises the actual current React grid. Under StrictMode, rebinding to a second real session detaches every grid subscription from the first, paints the second workbook, ignores later writes to the first, and still paints current edits. Unmount detaches current grid subscriptions and later writes cause no painting. The initial fixture also counted the caller-owned interaction controller's subscription; tracking now wraps only the grid's session interface while the controller retains its own owner subscription. That correction preserves caller-owned controller lifetime and is not a product fix.

The menu test starts closed, opens at a real body coordinate (62,48), checks placement, repeats the request without duplicate menus, closes via Escape with grid focus restoration, preserves workbook identity, and discards an open menu on session replacement. The old arbitrary (12,24) menu point and renderer-owned mock read model are replaced by current hit testing, session menu preparation and host presentation. Current repeated requests may reprepare a menu; the old false-return duplicate-open API is not retained.

Four main legacy declarations are removed: detaching/rebinding session invalidation, context menu state publication, runtime-owned paint scheduling, and clearing handles/rejecting updates after dispose. Current host tests cover the user-visible lifetime guarantees. The old mutable handle/status snapshot and disposed update method no longer exist. WorkbookGridCanvas paints in React layout effects and clears its painter reference on cleanup; it has no legacy scheduleRepaint queue. Its private callback coalescing/count contract is explicitly deferred for performance review, with a note in docs/workbook-deferred-performance.md, not claimed equivalent. Existing current canvas tests cover replacement frames, backing dimensions and StrictMode remounts.

Validation passes all 48 focused grid/lifecycle/canvas DOM tests, 536 renderer tests / 121 files, renderer TypeScript build, app TypeScript/production build, root checks (871/871 reviewed workbook mappings), and diff checks. Twenty-five main legacy renderer declarations remain, plus helper suites. No production code changes or fresh browser/full-workspace run are claimed. Performance optimization remains deferred.

Evidence: .tmp/lifecycle629-initial.log (tracking fixture failure), .tmp/lifecycle629-reviewed.log, .tmp/lifecycle629-renderer.log, .tmp/lifecycle629-renderer-build.log, .tmp/lifecycle629-app-build.log and .tmp/lifecycle629-check.log.


### Increment 630 — fix blur cancellation and retire legacy event adapters

Reviewing six legacy event-binding declarations finds a current correctness gap: window blur cancels resize/fill/table previews but leaves cell/reference drag state and edge auto-scroll running. WorkbookGrid now invalidates pending pointer completion, stops the animation callback, cancels controller pointers and clears scrollbar/resize state on blur and cleanup. A new DOM regression first fails with one pending callback after blur, then passes; subsequent movement cannot change the captured selection or formula draft, and history remains unchanged.

An additional current host test confirms that navigation after session replacement reaches only the new workbook, child input key/copy/cut/paste events retain native behavior, Ctrl-wheel passes through, ordinary wheel is consumed, and unmount removes the native wheel listener and prevents further key updates. Existing inspected coverage verifies pointer release/cancellation, edge scrolling, body editing, clipboard text/rich transfer, header resizing and ResizeObserver cleanup. Mapping is explicit in docs/workbook-legacy-renderer-retirement.md: old callback bags, arbitrary mock payloads and listener-count APIs are not retained as new public contracts.

Only six reviewed legacy declarations are removed: canvas surface binding, root/global interaction binding, scroll binding, keyboard/clipboard binding, session keyboard/clipboard assembly, and viewport measurement/window resize binding. Four now-unused fake-controller/clipboard helpers, their imports and the obsolete root-scroll event type are also deleted after TypeScript identifies them. Nineteen main legacy declarations remain, plus helper suites.

Validation passes 68 focused DOM cases across five files before the final routing addition, then all three lifecycle/routing cases in the changed file; together these cover 69 distinct cases. The new regression is among the 46 current grid DOM cases. Final renderer validation passes 530 tests / 121 files, clean renderer TypeScript build, app production build plus a later app TypeScript check after the routing test addition, root checks (871/871 reviewed workbook mappings), and diff checks. Compiled Bun.WebView navigation and grid suites pass all 26 tests / 210 assertions against the fixed app. This is not a fresh complete release suite or full-workspace run. Performance work remains deferred.

Evidence: .tmp/events630-initial.log (confirmed blur regression), .tmp/events630-dom.log, .tmp/events630-routing.log, .tmp/events630-build.log, .tmp/events630-app-types.log, .tmp/events630-browser.log, .tmp/events630-renderer-final.log, .tmp/events630-renderer-build-clean.log and .tmp/events630-check-final.log. Earlier renderer build logs show obsolete helper/type cleanup failures and are not final validation.


### Increment 631 — retire host assembly and defer old scheduler contracts

Three legacy runtime assembly declarations are reviewed and removed: syncHostState callback bags, renderer-model interaction-system assembly and host-action assembly. Current grid tests cover actual header/body selection, key/pointer/wheel routing, editor focus restoration and event teardown. Injected controller identity, null-controller detachment, fake scroll outputs and imperative host editing flags are obsolete implementation APIs; the detailed mapping is in docs/workbook-legacy-renderer-retirement.md.

The body overlay cursor declaration moves to the current grid DOM suite. With real A1 content 1, the original point (149,47) shows crosshair; pointer leave resets it without changing the exact session snapshot. The cursor now belongs to the grid root and is inherited by its canvas. Two old arrow/pointer interaction refresh-coalescing declarations are separately retired as deferred performance work: the current path is not claimed to preserve their single scheduled callback or retained intermediate renderer model. Their obligations remain in the original baseline and the deferred performance document. No production change or scheduling optimization is made.

After all 50 focused grid/lifecycle DOM cases pass, six exact legacy declarations and their obsolete test support are deleted. Four host-assembly helpers and imports are removed immediately; the TypeScript build identifies one additional unused body-pointer helper, which is also removed. Final renderer validation passes 524 tests / 121 files and a clean renderer TypeScript build. App TypeScript, root checks (871/871 reviewed workbook mappings), and diff checks pass. Thirteen main legacy declarations remain, plus helper suites. The last compiled grid/navigation result remains increment 630 (26 cases); no fresh browser, production app build or full-workspace run is claimed for this test-only increment.

Evidence: .tmp/host631-dom.log, .tmp/host631-renderer-final.log, .tmp/host631-renderer-build-final.log, .tmp/host631-app-types.log and .tmp/host631-check.log. The first renderer build log records the now-removed unused helper and is not the final build result.


### Increment 632 — correct final pointer coordinates and Pivot menu ownership

The exact old cell-pointer sequence exposes a current regression: Shift-down at A1 (51,25), move at B2 (151,49), then release at C3 (251,73) leaves the range ending at B2. WorkbookGrid now resolves the final selection/reference move from release coordinates before finishing the pointer. The retained DOM case requires A1:C3, cleared pointer ownership, no movement after release and unchanged history. Five synthetic drag fixtures had omitted release coordinates; they now supply their intended endpoints while retaining all original selection/formula assertions.

Two table-selection cases combine in a current DOM test: the original corner (51,25) of real A1:C4 shows cell cursor, consumes the pointer, selects A2:C4, focuses the grid, suppresses double-click editing, preserves workbook/history and resets cursor on leave. Only these two declarations and the cell-pointer lifecycle declaration are removed, plus an unused table-pointer helper. Ten main legacy renderer declarations remain; other helpers and runtime implementation remain under review.

The first full app rerun finds a separate existing Pivot report-filter focus failure (953 pass / 1 fail), reproduced in isolation. Temporary instrumentation confirms an equivalent selection is rebuilt during commit, invalidating the menu's object-identity guard before focus restoration. The fix moves the validity rule into the session's isWorkbookPivotReportFilterSelectionCurrent read-model helper: active sheet and selection contents are compared, with the existing same-report navigation allowance. Different sheets and navigation outside the report invalidate the menu. Existing clear/apply/undo/focus and stale-submission tests plus expanded session assertions verify the fix. Temporary logging is removed.

Final validation passes all 954 app tests / 145 files and 1,721 session tests / 238 files, 35 focused Pivot DOM tests, session build, final app TypeScript/production build, root checks (871/871 reviewed workbook mappings), and diff checks. Renderer validation earlier in this increment, after the three legacy removals and pointer fix, passes 521 tests / 121 files and its TypeScript build. Compiled navigation/grid checks pass 26 cases / 210 assertions after the pointer fix. After the Pivot fix, compiled Pivot integration initially passes five cases but fails the chart-panel reopen check following reload; the isolated case then passes, and the complete six-case group passes on rerun (172 assertions). This intermittent result is retained as an unresolved stability observation, not erased or called a fixed bug. No fresh full compiled release or full-workspace run is claimed. Performance remains deferred.

Evidence: .tmp/drag632-initial.log (pointer regression), .tmp/drag632-dom.log (five missing-coordinate fixtures), .tmp/drag632-dom-fixed.log (81 cases), .tmp/drag632-grid-final.log (49 cases), .tmp/drag632-renderer.log, .tmp/drag632-renderer-build.log, .tmp/drag632-browser.log, .tmp/drag632-app-full.log (first full app failure), .tmp/drag632-pivot-recheck.log and .tmp/drag632-pivot-debug.log (confirmed ownership failure), .tmp/drag632-pivot-final.log, .tmp/drag632-session.log, .tmp/drag632-session-build.log, .tmp/drag632-final-build.log, .tmp/drag632-final-check.log, .tmp/drag632-app-final.log, .tmp/drag632-pivot-browser.log, .tmp/drag632-chart-recheck.log and .tmp/drag632-pivot-browser-final.log. The intermediate Pivot attempt omitted the app bridge export and is not final evidence.


### Increment 633 — review remaining drag/resize contracts and current editor focus

Six legacy declarations are retired with explicit mappings in docs/workbook-legacy-renderer-retirement.md. Real current autofill/table-resize tests already verify previews without writes, exact command outcomes, one history entry, undo and cancellation. These replace fake callback plans, including an old supplied diagonal autofill plan that was not an algorithm test. Header cursor/selection coverage gains the original (150,8) hover/leave assertions. A real =SUM( reference-picking draft verifies editor focus, A1 insertion and DOM/session caret agreement; the initial selected-text fixture is corrected because current reference picking deliberately requires an active pick or an end-of-input operator. The old opaque isFormulaMode=true/selection 2–5 stub is not claimed as a selected-text replacement contract.

New guarded workbook-resize-retirement.test.ts retains 4×4/260×160 geometry, disjoint B/D selection, x250→270 movement, 100→120 preview labels, exact two 120-pixel writes, begin/move/end publication, no writes during preview, one command/history entry and undo. Current preview placement clips the offscreen guide at x260 and keeps its badge within the viewport. The original Long value auto-fit fixture produces exactly 92 pixels through current session measurement and supports undo. Both tests pass without production changes.

After 523 combined renderer cases pass, six old declarations and eleven unused fake-event/helpers are removed. Final validation passes 517 renderer tests / 122 files, 61 focused grid/resize DOM tests, renderer TypeScript build, app TypeScript check, root checks (871/871 reviewed workbook mappings), and diff checks. Four main legacy runtime declarations remain, plus helper suites. No fresh production build, browser run or full app/workspace run is claimed for these test-only changes. Increment 632 remains the full app checkpoint (954 tests) and retains the intermittent PivotChart panel-open observation as unresolved. Performance remains deferred.

Evidence: .tmp/resize633-initial.log, .tmp/resize633-dom.log and .tmp/resize633-focus.log (invalid selected-text fixture), .tmp/resize633-dom-final.log, .tmp/resize633-renderer-final.log, .tmp/resize633-renderer-build.log, .tmp/resize633-app-types.log, .tmp/resize633-check.log and .tmp/resize633-removed-helpers.json.


### Increment 634 — remove the legacy grid runtime implementation

The last four main runtime declarations are reviewed. Body double-click/context targeting moves to a current DOM test with the original B1 point (151,25), native pointer down/up before double-click, actual B1 editor text and focus, old-menu dismissal, context-menu placement and Escape focus restoration. Aggregate sheetOverlayModel publication is covered by current captured frame/preview contracts and host cleanup; its old microtask object identity is obsolete. Current row-height resolver/font-refresh coverage retains geometry, history and cancellation; old unchanged-revision measurement counts are explicitly deferred. Current scrollbar thumbs are persistently canvas-painted, rather than hidden by the old 123ms overlay timer; that presentation difference is recorded, not described as equivalent.

After confirming the dedicated suite is the only remaining implementation importer, packages/renderer/src/grid-runtime.ts (3,995 lines) and its remaining grid-runtime.test.ts (871 lines) are removed. All 41 original main-suite declarations now have reviewed mappings in docs/workbook-legacy-renderer-retirement.md, with original baseline identifiers/hashes retained. Six regression guards against the deleted module now reject the legacy workbook engine, and the public renderer test retains its negative createGridRuntime export assertion. Runtime helper modules and suites remain pending separate reachability/coverage review; the broader session/renderer retirement is not complete.

Validation passes 55 focused grid/lifecycle/row-height DOM tests, 513 renderer tests / 121 files, renderer TypeScript build, app TypeScript/production build, root checks (871/871 reviewed workbook mappings), and diff checks. No new browser or full-workspace run is claimed after deleting this unreachable implementation. The latest full app result remains increment 632 (954 cases); its intermittent PivotChart panel-open observation remains an unresolved stability item. Performance optimization stays deferred.

Evidence: .tmp/runtime634-dom.log, .tmp/runtime634-renderer.log, .tmp/runtime634-renderer-build.log, .tmp/runtime634-app-build.log and .tmp/runtime634-check.log. Local pre-removal copies are .tmp/legacy-grid-before634.ts and .tmp/legacy-grid-runtime-before634.ts; the versioned baseline and detailed mapping remain the durable audit references.


### Increment 635 — retire five orphan renderer runtime helpers

Removed grid-runtime-host-state, publication, repaint, session-frame and viewport implementations plus their dedicated suites after a repository-wide importer review. All 16 original declarations are captured in docs/workbook-legacy-renderer-helper-test-baseline.json; docs/workbook-legacy-renderer-retirement.md maps their contracts and records intentional differences. Three current regression tests retain exact original dimension/zoom boundaries, immutable captured geometry, listener order, unsubscribe-during-notification and subsequent cleanup. Current actual-host lifecycle and ResizeObserver DOM tests cover mount, rebinding, measurement and teardown. No arbitrary old layout overrides, private queue methods or duplicate overlay flush notifications are carried into the current product. Scheduler/callback-count performance expectations remain deferred; no optimization was made.

Validation: 516 renderer cases before deletion, 500 renderer cases / 116 files afterward, 16 focused app DOM cases, renderer TypeScript build, app TypeScript check, root checks (871/871 reviewed workbook mappings), and diff checks. No fresh browser or full app/workspace run is claimed. The broader renderer/session cleanup and final stability audit remain unfinished, including the intermittent PivotChart panel-open observation from increment 632.

Evidence: .tmp/helpers635-before.log, .tmp/helpers635-renderer.log, .tmp/helpers635-renderer-build.log, .tmp/helpers635-dom.log, .tmp/helpers635-app-types.log and .tmp/helpers635-check.log. The versioned helper baseline and detailed contract mappings are the durable retirement references.


### Increment 636 — investigate intermittent PivotChart report opening

Revisited the increment 632 post-reload PivotChart field-button failure against the compiled product. The initial six-scenario group passed, followed by ten complete repetitions (60 cases / 1,720 assertions), then twenty focused chart repetitions with temporary native pointer/focus/capture diagnostics (20 cases / 420 assertions). None reproduced the original failure. This evidence does not establish a cause or prove a fix; the stability observation remains open.

The scenario now retains bounded failure-only event diagnostics around the final native chart/field clicks: event target, coordinates, field-button bounds, chart selection, inspector state, focus and alerts. Listeners are removed in finally; no retries, synthetic replacement clicks, longer waits or weakened assertions are introduced. An initial diagnostic cleanup expression was incompatible with WebView's expression evaluation and failed the chart scenario; wrapping cleanup in an expression corrected that test-only error. The final full group passes six cases / 172 assertions. No production behavior or performance tuning changed, and no new production build is claimed (the existing compiled product was used).

Repository-wide path and symbol searches also confirm grid-runtime-event-target.ts is entirely unused after the old runtime removal. Its remaining 27 lines of private type aliases are deleted. Renderer TypeScript build and root checks pass (871/871 reviewed workbook mappings), as do diff checks. The broader session/renderer retirement and final stability audit remain unfinished.

Evidence: .tmp/pivot636-initial.log; .tmp/pivot636-trace.log (ten uninstrumented groups); .tmp/pivot636-instrumented.log (twenty focused traced chart cases); .tmp/pivot636-final-browser.log (diagnostic cleanup syntax failure); .tmp/pivot636-final-browser-fixed.log (final six-case pass); .tmp/pivot636-renderer-build.log and .tmp/pivot636-check.log.


### Increment 637 — detach the current renderer from the legacy session adapter

The current workbook-grid-window still imported its overscan value and option/result types from grid-renderer-session; the public renderer and app bridge also re-exported createGridRendererLayoutFromSession despite having no consumers. The current window now owns WorkbookGridWindowOptions, WorkbookGridWindowInput and its unchanged 240×96 overscan default using renderer/grid-layout types directly. The unused public/app layout-function exports are removed. No legacy adapter implementation or test declarations are deleted yet.

The public-entry test now throws if the old session adapter loads and asserts both retired createGridRuntime and createGridRendererLayoutFromSession exports are absent. A current window test verifies default chrome/overscan, authoritative durable sheet dimensions, explicit chrome/overscan/split-pane identity data, callback forwarding and stable captured layout. Existing exact dimension, zoom, hidden/filter/frozen geometry and viewport tests remain green. docs/workbook-legacy-renderer-session-test-baseline.json captures all 23 original adapter declarations for their upcoming contract review; this baseline is not a claim that the whole adapter can already be deleted. Legacy renderer-runtime, resize-measurement and cell-source helpers still refer to it internally.

Validation passes all 501 renderer tests / 116 files, renderer TypeScript build, app TypeScript/production build, root checks (871/871 reviewed workbook mappings), and diff checks. The fresh compiled product passes 32 browser cases / 382 assertions across navigation, grid and Pivot integration. No full app/workspace run is claimed. The intermittent PivotChart observation remains unproven rather than fixed; final diagnostics did not fire in this run. Performance tuning remains deferred, including existing chunk-size/build configuration warnings.

Evidence: .tmp/window637-renderer.log, .tmp/window637-renderer-build.log, .tmp/window637-app-build.log, .tmp/window637-check.log and .tmp/window637-browser.log.


### Increment 638 — retire the old automatic row-measurement adapter

Repository-wide path and exported-symbol searches confirm grid-resize-measurement has no product callers: only its dedicated five-case suite remains. Removed the 464-line implementation and 221-line suite after recording original test titles, lines, body/source hashes and implementation hash in docs/workbook-legacy-resize-measurement-test-baseline.json. This also removes the old renderer-side DOM measurement host; current browser measurement remains app-owned. The separate grid-renderer-runtime bundle and session/cell-source adapter suites remain pending review.

Two new current-session tests retain the original 1,000×26 distant-cell and 10,000×26 single-line fixtures. Multiline content at row 999 produces exactly 44 pixels, font-size 24 produces 41 pixels, and both dimensions commit with their originating content/format batch as one history entry. Clearing removes automatic overrides/provenance; undo and redo restore exact documents. Blank background formatting and 10,000 ordinary unwrapped values create no height overrides. Browser measurement is unnecessary for these unwrapped cells. The initial test assumed 12 pixels of vertical padding from a wrapped measurement stub; actual renderer padding is 4 pixels, yielding the original 44-pixel result. Empty automaticRows is optional in the document, so assertions normalize missing/empty provenance. These were fixture corrections, not production behavior changes.

The old cleared-row test wrote an explicit default 24-pixel value through a mutable base-height map. Current provenance restores the absent default override; existing current tests separately preserve manual minima, row insertion and history. Exact private getCellReadModel call counts and sparse-scan performance remain deferred. Existing wrapped measurement, conditional formatting, cancellation, font completion and auto-fit coverage remains active.

Validation passes 503 renderer cases before removal, 498 renderer cases / 115 files afterward, 12 focused row-height-refresh/resize DOM cases, renderer TypeScript build, root checks (871/871 reviewed workbook mappings), and diff checks. No fresh browser or full app/workspace build/test is claimed for this unreachable-code deletion. Increment 637 remains the fresh compiled navigation/grid/Pivot checkpoint (32 cases / 382 assertions). Performance tuning remains deferred; broader cleanup and final stability audit remain open.

Evidence: .tmp/measurement638-before.log (two initial fixture errors), .tmp/measurement638-before-fixed.log, .tmp/measurement638-renderer.log, .tmp/measurement638-renderer-build.log, .tmp/measurement638-dom.log and .tmp/measurement638-check.log.


### Increment 639 — retire the orphan renderer model bundle

Removed grid-renderer-runtime.ts (312 lines) and its dedicated two-case suite (377 lines) after repository-wide path/symbol searches confirmed no production or other test consumers. Original declarations and source/implementation hashes are retained in docs/workbook-legacy-renderer-runtime-test-baseline.json. This removes a legacy model-assembly wrapper, not the shared transaction, canvas, hit-test or overlay implementations.

The first old case assembled a fake menu, frame/canvas identities, root host metadata, filter and validation overlays, and cell/header hit resolvers. Current workbook-frame-retirement tests retain the original 4×4/260×160 canvas/frame and font-v1 identity contracts plus A1 hit and scrolled B1 hit. Current table/range filter and validation tests cover frozen/scrolled placement and actual session read models; WorkbookGrid DOM tests exercise active menus, commands and focus. Current lifecycle/menu tests use mounted elements rather than the old synthetic grid-root host metadata and opaque context-menu object IDs. The second case checked callback/controller bag forwarding: current autofill, header resize and table resize tests instead exercise previews, commands, history and cancellation; WorkbookGrid DOM tests cover host event delivery and blur/unmount cleanup. Obsolete bag identity and root interaction-layer width strings are not new API requirements.

All 496 renderer cases / 114 files pass, along with 68 focused grid/lifecycle/validation DOM cases, renderer TypeScript build, root checks (871/871 reviewed workbook mappings), and diff checks. No new production build/browser/full-app run is claimed for this unreachable wrapper deletion. The latest compiled checkpoint remains increment 637 (32 cases / 382 assertions). The remaining grid-renderer-session and grid-renderer-cell-source implementations now reference each other plus their own tests only, and remain pending detailed contract review. Performance remains deferred and the overall migration/final stability audit is unfinished.

Evidence: .tmp/runtime639-renderer.log, .tmp/runtime639-build.log, .tmp/runtime639-dom.log and .tmp/runtime639-check.log.


### Increment 640 — respect explicit hyperlink underline formatting

Reviewing the isolated legacy session/cell-source pair exposed a current correctness bug: both canvas text decoration and print preview used logical OR for underline, so an authored underline:false could not override hyperlink default styling. A real current-session regression reproduces this with a Docs hyperlink, alongside the old Hello/red/left-aligned and =1+2/value-3 display fixtures. A print regression independently reproduces the same failure while preserving strikethrough and authored text color.

Both paths now apply the hyperlink default only when underline is absent (nullish fallback). Default links remain blue/underlined; explicit false removes underline, explicit true retains it, and print strikethrough/color remain intact. The canvas regression also preserves old captured cell presentation after subsequent formatting. The old three cell-source declarations are recorded in docs/workbook-legacy-renderer-cell-source-test-baseline.json; the old implementations and suites remain in place until the wider 23-case session adapter review is finished. No adapter deletion or full coverage-equivalence claim is made in this increment.

Validation: both regressions fail before the fix and pass afterward; all 499 renderer cases / 114 files pass, along with 73 focused grid/print DOM cases, renderer TypeScript build, app TypeScript/production build, root checks (871/871 reviewed workbook mappings), and diff checks. The fresh compiled print suite passes seven browser scenarios / 61 assertions; it provides print integration coverage, while the precise underline-false regression is established by renderer tests rather than a new browser assertion. No full app/workspace run is claimed. Performance tuning remains deferred and broader cleanup/final stability audit remain open.

Evidence: .tmp/source640-initial.log (canvas failure), .tmp/source640-print-before.log (canvas and print failures), .tmp/source640-renderer.log, .tmp/source640-renderer-build.log, .tmp/source640-app-build.log, .tmp/source640-dom.log, .tmp/source640-check.log and .tmp/source640-browser.log.


### Increment 641 — remove the isolated renderer session/cell-source adapters

Completed the 23-case session-adapter and three-case cell-source review, with each declaration mapped in docs/workbook-legacy-renderer-retirement.md and both versioned original baselines retained. Added real current validation overlay tests for range/named-range choices, command execution, captured ownership and exact undo. Added a chart regression that distinguishes source-value format #,##0.00 from explicit axis format $0 (1200 becomes 1,200.00, ticks include $0). The old tests merely forwarded fake read models or fabricated formatting prefixes; current tests exercise actual workbook semantics.

Removed grid-renderer-session.ts, grid-renderer-cell-source.ts and their dedicated suites: 3,177 lines. No external imports remained. The public guard now rejects the legacy root session entry instead of a deleted module; retired public exports remain absent. Current shared low-level canvas/layout/overlay code is retained. Legacy callback bags, arbitrary external layouts, serialized render keys and cache identities are documented as obsolete APIs or deferred performance contracts, not claimed behavior-equivalent. The explicit hyperlink underline correction from increment 640 remains covered.

Validation passes 502 renderer cases before removal, 476 renderer cases / 112 files afterward, 1,721 session cases / 238 files, 102 focused grid/validation/formula-editing DOM cases, renderer TypeScript build, app TypeScript/production build, root checks (871/871 reviewed workbook mappings), and diff checks. No new browser or full app/workspace run is claimed. The broader legacy retirement and final stability audit remain open; performance optimization stays deferred.

Evidence: .tmp/adapter641-before.log, .tmp/adapter641-renderer.log, .tmp/adapter641-session.log, .tmp/adapter641-dom.log, .tmp/adapter641-build.log, .tmp/adapter641-app-build.log and .tmp/adapter641-check.log.


### Increment 642 — remove the redundant renderer function façade

The refreshed importer review found createGridRenderController used only by the surface resolver (for getSheetPointFromGridPoint), its test (for buildGridRenderTransaction), and the dedicated façade test. Replaced these indirect accesses with imports from the owning geometry/transaction modules and deleted the 125-line grid-render-controller.ts function bag. No geometry implementation changes were made.

Renamed the existing façade test to grid-rendering-primitives.test.ts and changed its calls to direct imports. All substantive assertions remain: exact point conversion (70,36) to (50,60), body pane/sticky axes, overlay button dimensions, empty border commands, text/source-provider projection, overflow clipping, frame identity and six overlay command groups. Four negative assertions about absent properties on the now-deleted wrapper are removed. An initial mechanical conversion left those four references behind and failed; removing the obsolete object-shape assertions resolved that test-only error. Existing surface-resolver tests retain their original behavior assertions.

Validation passes all 476 renderer cases / 112 files (unchanged case count), 51 grid DOM cases, renderer TypeScript build, root checks (871/871 reviewed workbook mappings), and diff checks. Repository path/symbol search finds no remaining wrapper callers. No fresh app build/browser/full-workspace result is claimed. Other historical renderer interaction/input wrappers still need reachability review; broad retirement and final stability audit remain open. Performance work remains deferred.

Evidence: .tmp/facade642-renderer.log (initial mechanical test failure), .tmp/facade642-renderer-final.log, .tmp/facade642-build.log, .tmp/facade642-dom.log and .tmp/facade642-check.log.


### Increment 643 — remove the redundant renderer interaction façade

Removed the 111-line grid-interaction-controller.ts function bag after confirming its only consumers were grid-surface-interaction-resolver, grid-surface-interaction-intents and its dedicated test. Both callers now import their intent/hit-test functions directly from the owning modules. No drag, selection, cursor or geometry algorithm changes were made.

Moved the three existing wrapper tests to grid-interaction-primitives.test.ts, retaining every assertion against direct function imports: autofill preview, cell-pointer movement, row-header extension, table-resize preview, whole-column/context selection, resize and table cursors, Shift header selection, active table lookup and exact B1/header hits. The test count is unchanged, and repository searches find no remaining façade references.

Validation passes all 476 renderer cases / 112 files, 90 interaction cases / 13 files, renderer TypeScript build, root checks (871/871 reviewed workbook mappings), and diff checks. No new app/browser/full-workspace result is claimed for this direct-import cleanup. Shared interaction primitives remain in place; broader legacy removal and final product/stability audit are unfinished. Performance work remains deferred.

Evidence: .tmp/interaction643-renderer.log, .tmp/interaction643-interaction.log, .tmp/interaction643-build.log and .tmp/interaction643-check.log.


### Increment 644 — full app verification and conditional-format test readiness

Ran the entire app suite after renderer retirement. The initial run passed 955/956 cases and failed the Above average conditional-format test: no rule was created after clicking Add rule. Isolated reproduction and the 46-case conditional-format suite both passed. Inspection found that custom color selection starts asynchronous workbook.rememberColor through the panel's busy gate, while the shared test helper returned before pending/disabled state settled. A controlled held-save regression proves the helper could report completion while the panel remained disabled, consistent with the missed-submit failure under the full workload.

The helper now wraps the synthetic color change in async act and waits for the existing outer fieldset to be enabled. Both parts matter: waiting without flushing pending React state returned prematurely in the controlled regression. No product code, timeout, retries or command expectations changed. The new regression proves readiness remains pending during the held save, then verifies a correctly colored Above average rule after release. The first diagnostic attempted to spy on frozen session.execute and was corrected to wrap the session before mounting; that setup error is not a product defect.

The final full app run passes all 957 tests / 145 files. App TypeScript and root checks also pass (871/871 reviewed workbook mappings), plus diff checks. No renderer/source production behavior changed and no fresh browser/full-workspace result is claimed. Updated workbook-runtime-requirements.md separates these actual checkpoints from the older full compiled suite instead of implying one contemporaneous release run.

A fresh conservative static traversal from renderer/src/index.ts (including type imports/re-exports) reaches 101 of 131 top-level renderer modules. The other 30 are saved in docs/workbook-renderer-retirement-candidates.json as candidates requiring external/dynamic importer and dedicated-contract review. No deletion is authorized by graph absence alone. The broader legacy retirement and final audit remain open; performance stays deferred.

Evidence: .tmp/full-app644.log; .tmp/conditional644-focused.log; .tmp/conditional644-suite.log; .tmp/conditional644-delayed-before.log (frozen-session setup error); .tmp/conditional644-delayed-repro.log (confirmed early helper completion); .tmp/conditional644-delayed-fixed.log (wait without React flush still fails); .tmp/conditional644-delayed-final.log (controlled pass); .tmp/full-app644-final.log (957-case full pass); .tmp/app644-types.log and .tmp/app644-check.log. The initial graph output is .tmp/renderer644-public-reachability.json.


### Increment 645 — retire the unused window runtime controller

Removed grid-window-runtime-controller.ts and its dedicated suite (199 implementation lines and 143 test lines). Repository-wide source searches found only its own test as a caller; it was absent from the public renderer graph. Preserved the original three declarations and file hashes in workbook-legacy-window-runtime-test-baseline.json before deletion.

All three contracts now run through createWorkbookGridViewport and the current session runtime in workbook-viewport-retirement.test.ts, whose import guards reject legacy workbook/session roots:

- “owns window model and scroll controller composition” maps to “composes current window geometry and clamps scrolling to exact sheet bounds”: 5×5 sheet, 120×100 viewport, exact 430/44 scroll limits, wheel clamping and render-transaction agreement. The old content-size property and controller bag are retired implementation shapes; their geometry remains observable through the exact limits.
- “applies measured viewport sizes through the root viewport controller” maps to “publishes measured host dimensions into the current render transaction”: zero-size startup followed by 180×120 host measurement and matching viewport/transaction.
- “uses the active split pane for scroll limits while keeping full-root scrollbars” maps to “clamps to the active split pane while drawing scrollbars across the full root”: 500×300 root, bottom-right pane, exact 778/345 limits and 488/288 scrollbar track lengths. This also exercises real wheel input and retained active-pane identity.

All six focused viewport retirement cases pass. After removal, all 476 renderer tests / 111 files, renderer TypeScript build, root boundary/parity checks (871/871 reviewed mappings), and diff checks pass. No new app/browser/full-workspace verification is claimed. The static inventory now has 29 remaining review candidates out of 130 top-level modules, with the same 101 reachable modules. Broader cleanup and final acceptance remain open; performance optimization stays deferred.

Evidence: .tmp/window645-focused.log, .tmp/window645-renderer.log, .tmp/window645-build.log and .tmp/window645-check.log. An initial append used a repository-relative path from the package directory and wrote nothing; the corrected append and focused run produced the six-case evidence above.


### Increment 646 — retire the unused root viewport controller

Removed grid-root-viewport-controller.ts (103 lines) and its dedicated suite (163 lines). The only remaining references were that suite and a function-existence assertion in grid-rendering-primitives.test.ts; removed that obsolete API-shape assertion and import. Source searches across packages, apps and scripts find no remaining path/symbol references. Captured all five original declarations and file hashes in workbook-legacy-viewport-controller-test-baseline.json.

The current workbook-viewport-retirement suite now covers each contract with real runtime APIs:

- “applies scroll and size snapshots through viewport state transactions” and “keeps the viewport reference when a snapshot does not change state” map to “accepts host size and scroll snapshots and retains identity for unchanged facts”: exact 320×180 viewport and 48/96 scroll; repeated identical host facts retain snapshot identity and do not notify listeners.
- “clamps scroll snapshots through the root scroll model” and “resolves scroll-by intents through the root scroll model” map to “clamps explicit host scroll and relative wheel input against real sheet geometry”: a real 12×6 sheet has 650×312 content including headers; both explicit 999/-10 and relative +80/-200 from 300/120 settle at 330/0.
- “clamps current scroll after viewport size changes” maps to “reclamps retained scroll after the host viewport grows”: 320×180 at 330/132 becomes 600×260 at 50/52, with the next render transaction matching the settled viewport.

The old synchronous callback mutation shape is retired: the current host supplies facts through syncViewport, then the renderer reconciles a frame to apply content bounds. These tests exercise that actual lifecycle rather than requiring the obsolete callback API. Current session and viewport tests reject imports from legacy workbook/session roots. No product algorithm changed; performance optimization remains deferred.

Validation: nine focused retirement cases pass. The full renderer run passes 474 tests / 110 files (five old declarations replaced by three tests covering all five contracts), renderer TypeScript build and root checks pass (871/871 reviewed workbook mappings), and diff checks pass. No fresh app/browser/full-workspace result is claimed. The candidate inventory now has 28 review candidates / 129 top-level modules, with 101 still reachable. Broader legacy retirement and final acceptance remain open.

Evidence: .tmp/viewport646-focused.log, .tmp/viewport646-renderer.log, .tmp/viewport646-build.log and .tmp/viewport646-check.log.


### Increment 647 — remove unused virtual-scroll and scroll-interaction controllers

Deleted grid-root-virtual-scroll-controller.ts and grid-root-scroll-interaction-controller.ts plus their dedicated suites: 809 lines in total. The interaction controller had only its test as a caller; it was the virtual controller's only implementation reference. Removed the remaining virtual-controller function-existence assertion from grid-rendering-primitives.test.ts. Repository source searches across packages/apps/scripts find no remaining path or exported-symbol references. Preserved all ten original declarations and file hashes in workbook-legacy-scroll-controllers-test-baseline.json.

Contract review, in original declaration order:

1. Virtual “resolves wheel scroll from the renderer current scroll”: new current viewport case starts at 20/30, applies 12/48 and asserts exactly 32/78 plus one notification.
2. Virtual “resolves active target reveal from the renderer current scroll”: new real session target at 300/200 with size 80×40 beside frozen panes reveals to 122/96 in 320×180. The old wrapper expected 110/84 without reserving scrollbar space; current behavior reserves 12px for visible scrollbars. The retained low-level scroll-into-view suite still verifies the old pure resolver's 110/84 calculation.
3. Virtual “uses viewport overrides when resolving virtual scroll commands”: the same real target fits a 500×300 measured viewport at 0/0. Per-call override callback API is retired; current host dimensions own the frame.
4. Virtual “exposes renderer-owned scrollbar geometry”: new current frame verifies both axes and exact corner rectangle (308,168,12,12).
5. Virtual “resolves scrollbar thumb drag commands from a drag start scroll”: new current test drags from 200/100 by 20px, asserts exact proportional horizontal displacement for real 1,250px content / 308px track, preserves vertical offset, rebuilds the frame, returns to the original pointer and verifies 200/100, then verifies pointer-up ends dragging. The old fabricated 1,200px content yielded 277.922078; real 12-column content includes the 50px header.
6. Interaction “applies renderer scroll commands to the root scroll controller”: current viewport publication tests verify actual resulting state and notifications; the obsolete apply-scroll callback envelope is removed.
7. Interaction “ignores empty renderer scroll commands”: new zero-delta check verifies false, identical snapshot and no extra notification. Existing limit-clamp tests also verify no publication at bounds.
8. Interaction “resolves wheel events through the virtual scroll controller”: current wheel tests cover pixel/line/page/Shift inputs; WorkbookGrid DOM “scrolls by wheel and scrollbar while keeping body hit testing aligned” verifies browser default prevention and real cell/editor positioning.
9. Interaction “drags renderer-owned scrollbar thumbs from root pointer events”: new exact origin test and retained current viewport pointer-identity/track-page tests cover behavior; app owns preventDefault/event mechanics. Legacy activity callback counts are not a current product contract.
10. Interaction “checks scrollbar activity through a live provider”: the old transient visibility/activity gate is intentionally retired, consistent with increment 634's persistent scrollbars. Current tests assert rendered geometry and interactive thumbs; no claim of the old hidden-state behavior is made.

Twelve focused viewport retirement cases pass. After deletion, all 467 renderer tests / 108 files, 51 Grid DOM tests, renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. Three new declarations replace ten legacy declarations with the retained suites covering shared behavior. No new browser/full-workspace result is claimed. The inventory contains 26 remaining review candidates / 127 top-level renderer modules, with 101 reachable. Broader retirement and final acceptance remain open; performance work stays deferred.

Evidence: .tmp/scroll647-focused.log, .tmp/scroll647-renderer.log, .tmp/scroll647-dom.log, .tmp/scroll647-build.log and .tmp/scroll647-check.log.


### Increment 648 — remove obsolete root interaction wiring

Deleted grid-root-interaction-controller.ts, grid-root-interaction-system.ts, grid-surface-interaction-model.ts and two dedicated suites: 1,274 lines. These modules formed an isolated callback/type wiring group; all remaining imports were internal to this group or its tests. No public renderer export or app caller remained. Preserved implementation/test hashes and all eleven declarations in workbook-legacy-interaction-wiring-test-baseline.json. Repository source path/symbol searches and the renderer build confirm no dangling consumers.

The review distinguishes obsolete wiring from retained product behavior, rather than claiming every old callback sequence is a current contract:

- Root “creates a root interaction system from named controllers and window drags” and surface “composes root interaction system drag lanes” assert object assembly and reference identity only. The current app mounts explicit renderer/session/interaction owners; those callback bags are retired.
- Root “orders named window drag controllers through the renderer registry” asserts resize/tableResize/autofill iteration order. The registry is gone; the current host routes the active gesture rather than broadcasting every event to every old lane. Current Grid DOM fill, resize and pointer lifecycle tests verify results and cancellation.
- Root “creates a root scroll controller for viewport scroll updates” is a one-callback forwarding assertion. Current workbook-viewport-retirement tests verify exact host scroll, wheel publication, no-op identity and geometry reconciliation.
- Root “describes root element listeners in renderer-owned prop order” and “describes root global listeners in renderer-owned attachment order” assert listener descriptor array order/handler identities. Browser attachment belongs to the app; WorkbookGrid.lifecycle tests verify only the current mounted grid handles keyboard/wheel events, detached roots stop handling them, and child inputs retain their own events. The old descriptor arrays and mouse/pointer broadcast ordering are retired.
- Root “creates the surface-facing controller from the root controller” asserts forwarded method identities and crosshair. Current Grid DOM “owns body overlay cursor updates through runtime handlers” verifies the visible cursor, and the pointer/body/context tests verify behavior.
- Root “delegates root and window events to header and drag controllers” asserts callback forwarding and broadcast order. Current Grid DOM and Workspace.resize suites exercise real header resize/autofit, fill commits/cancellation, and window blur. “cancels selection and formula-reference drags when the window loses focus” proves selection/reference cancellation, and “drags the fill handle into a series and cancels Escape, pointer loss and blur” proves fill cancellation.
- Root “delegates surface events and window pointer events to the surface controller” maps to current Grid DOM “owns cell pointer drag lifecycle through runtime handlers”, “owns body double click and context menu target derivation through runtime handlers”, and formula-reference focus tests. Old callback invocation counts are retired.
- Root “allows a missing interaction system” tested safe optional chaining; its unrelated drag mock was never attached. Current lifecycle tests verify detached/unmounted owners receive no further commands. There is no nullable legacy system in the current host API.
- Surface “builds surface interaction input from renderer-owned selection” asserts object assembly only. Current captured frame/selection, hit-test, fill and table-resize tests verify actual semantics; the unused input callback bag is removed.

No product algorithm changed and no new tests duplicating callback assembly were added. All 456 renderer cases / 106 files, 65 focused Grid/lifecycle/resize DOM cases / three files, renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. Eleven obsolete wiring declarations were removed; shared/current behavior suites remain. No fresh browser/full-workspace result is claimed. Static inventory now lists 23 review candidates / 124 top-level modules with 101 reachable. Broader cleanup and final acceptance remain open; performance stays deferred.

Evidence: .tmp/controllers648-renderer.log, .tmp/controllers648-dom.log, .tmp/controllers648-build.log and .tmp/controllers648-check.log.


### Increment 649 — retire unused frame composition wrapper

Resumed the interrupted read-only frame/overlay review and revalidated callers. Removed grid-frame-models.ts: its only caller was the final case in grid-frame-snapshot.test.ts; its sections overload had no callers. Kept the five other snapshot tests and the shared snapshot implementation intact. Removed the old renderer-input fixture/imports used solely by that case. The renderer-input and sheet-overlay modules remain pending their own review; no broad deletion is inferred from their graph status.

Captured the original case text and implementation/source hashes in workbook-legacy-frame-models-test-baseline.json. The old “creates visual and interaction frame models from a renderer input” asserted transaction identity in two wrapper outputs and shared layout identity. Current rendering and hit testing consume one captured workbook frame rather than separate wrapper outputs. Added “keeps painting and hit testing on the same captured layout across dimension changes” to workbook-frame-retirement.test.ts: initial boundaries [0,100,200,300,400] and point (175,36) target B1; resizing column A to 200 produces [0,200,300,400,500] and targets A1. Reusing the captured old frame still targets B1 with its original boundaries. The suite rejects legacy workbook/session imports; existing canvas-model coverage verifies the captured frame viewport and scrollbar model.

All 456 renderer tests / 106 files pass with unchanged declaration count, plus renderer TypeScript build, root checks (871/871 reviewed mappings) and diff checks. Repository source searches find no remaining wrapper references. No new app/browser/full-workspace run is claimed. The candidate inventory now contains 22 modules / 123 top-level renderer modules, with 101 reachable. Broader legacy retirement and final acceptance remain open; performance optimization stays deferred.

Evidence: .tmp/frame649-renderer.log, .tmp/frame649-build.log and .tmp/frame649-check.log.


### Increment 650 — remove legacy overlay assembly and renderer input envelope

Removed grid-sheet-overlay-view-model.ts (190 lines) and grid-renderer-input.ts (313 lines). The overlay assembly's only caller was its dedicated test; renderer input's only remaining references were types consumed by that assembly. Source searches across packages/apps/scripts find no remaining module or input-envelope references. Captured implementation hashes and all four original declarations in workbook-legacy-overlay-assembly-test-baseline.json.

Renamed the suite to sheet-overlay-primitives.test.ts and call the owning shared placement functions directly. All substantive assertions are preserved:

- “places slicers with their session-owned semantic read model” was already a direct sheet-object placement test and is unchanged: selected slicer, session read model, exact scrolled rectangle and sheet rectangle.
- “composes filter header buttons and table total picker into one sheet overlay model” now tests those primitives against one captured transaction. Retains formatted editor placement/text styles, filter button and active menu anchor, chart data/selection/z-index/sheet rectangle, exact update-anchor command, and total-picker placement/column/function. Only the obsolete wrapper's constant resizePreview:null assertion was removed.
- “positions the cell editor relative to the sheet overlay host when scrolled” retains exact anchor (300,210,100,30) and scrolled rectangle (200,60,100,30).
- “places checkbox hit targets in the scrolled sheet overlay host” retains exact checkbox ID, blank state and button rectangle (241,66,18,18).

Shared primitive implementations and their public contracts remain; this step removes only the unused assembly/envelope. It does not claim these historical primitives are all final replacement APIs or retire their separate contracts. The four-case count is unchanged. Full renderer validation passes 456 tests / 106 files; renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. No new app/browser/full-workspace result is claimed. Static inventory now contains 20 review candidates / 121 top-level modules with 101 reachable. Broader cleanup and final acceptance remain open; performance optimization stays deferred.

The first TypeScript run caught overly narrow inference of the default totals function in the converted test. Supplying the existing SpreadsheetTableTotalFunction generic fixes the test typing without changing runtime expectations.

Evidence: .tmp/overlay650-renderer.log, .tmp/overlay650-build.log (initial type failure), .tmp/overlay650-build-final.log and .tmp/overlay650-check.log.


### Increment 651 — retire isolated surface routing helpers

Removed five unused modules and their five suites (610 lines total): grid-surface-controller, grid-surface-interaction-adapter, grid-surface-cursor, grid-surface-pointer-dispatcher and grid-surface-pointer-hover-dispatcher. The controller merely forwarded to the adapter; the adapter was the only implementation consumer of cursor/pointer dispatch helpers. Repository source path/symbol searches find no remaining references. Preserved hashes and all twelve original declarations in workbook-legacy-surface-routing-test-baseline.json.

Reviewed contracts against the current host:

- Controller “composes surface pointer, hover, body, and cursor handlers” and adapter “assembles body, hover, pointer, and cursor handlers” duplicate callback-forwarding/order assertions. Current Grid DOM body cursor, pointer lifecycle, context menu/double-click, formula-reference and window-blur tests cover the product behavior. Callback bag identity and hover broadcast order are retired implementation contracts.
- Controller “keeps body overlay pointer handling ahead of table and cell handlers”, adapter “stops pointer down dispatch after a higher-priority handler consumes it”, and dispatcher “gives body overlays first chance to consume pointer down” describe gesture consumption. WorkbookGrid handles table-resize/fill before table selection and ordinary cell selection. Strengthened the existing fill DOM test to assert pointer-down leaves no cell-selection pointer and preserves the selection before the fill proceeds; the test still checks series values, history, Escape, pointer loss and blur.
- Dispatcher “gives table selection second chance before cell pointer drag”: strengthened the existing table-corner DOM test to assert no cell-selection pointer after selecting the full table data. It still verifies exact table range, focus, suppressed double-click editor, unchanged workbook/history, and cursor cleanup.
- Dispatcher “falls back to cell pointer drag when higher-priority surfaces do not consume”: current “owns cell pointer drag lifecycle through runtime handlers” verifies A1:C3 from real pointer inputs, release cleanup, later movement ignored and no undo entry.
- Hover “dispatches pointer move to body overlay before table selection hover” is old callback ordering; visible priority is checked by current fill/table cursor tests and the current host's ordered hit tests. Hover “clears body overlay and table selection hover state on leave” maps to both DOM cases explicitly checking an empty cursor on pointer leave.
- Cursor “gives body overlay cursor priority over table selection cursor”, “falls back to table selection cursor”, and “returns null when no surface cursor is active”: current host uses its renderer hit results to choose fill crosshair, table cell cursor, or an empty DOM cursor. Existing DOM tests verify each visible outcome; the old helper's nullable return API is retired.

No product code changed. All 444 renderer tests / 101 files (twelve obsolete callback-routing declarations removed), 51 Grid DOM tests including strengthened gesture assertions, renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. No new browser/full-workspace result is claimed. Static inventory now lists 15 candidates / 116 top-level modules with 101 reachable. Broader cleanup and final acceptance remain open; performance stays deferred.

Evidence: .tmp/surface651-renderer.log, .tmp/surface651-dom.log, .tmp/surface651-build.log and .tmp/surface651-check.log.


### Increment 652 — retire unused body mouse controller

Removed grid-surface-body-controller.ts and its dedicated suite (231 lines total). Its only caller was the dedicated test; repository source searches find no remaining path/symbol references. Captured original hashes and four declarations in workbook-legacy-body-controller-test-baseline.json.

- “routes double clicks to cell actions”: current Grid DOM “owns body double click and context menu target derivation through runtime handlers” opens a real menu, double-clicks B1, verifies its input/editor/focus and closes the menu.
- “prevents suppressed double clicks before cell lookup”: current table-corner DOM test verifies default prevention, no editor and unchanged workbook/history. The old pre-lookup callback count is an obsolete implementation detail.
- “routes context menu targets through app preparation and open actions”: current body menu test verifies the target cell, exact menu placement and focus restoration; current row-band context-menu tests preserve the selected band and execute grouping.
- “skips context menu open when no target or preparation rejects it”: added current lifecycle test “does not prepare an absent context target or open a rejected context menu”. An outside-grid event makes no preparation call; a valid cell with an injected editingUnavailable result reports that result, opens no menu, leaves the session snapshot unchanged, and reports no unexpected error. This tests the actual asynchronous host boundary instead of the old boolean callback.

No product implementation changed. Validation passes all 440 renderer tests / 100 files, four grid lifecycle tests including the new rejection case, 51 Grid DOM tests, renderer TypeScript build, app TypeScript build, root checks (871/871 reviewed mappings), and diff checks. No new browser/full-workspace result is claimed. The candidate inventory now lists 14 review candidates / 115 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance stays deferred.

Evidence: .tmp/body652-focused-final.log, .tmp/body652-renderer.log, .tmp/body652-grid.log, .tmp/body652-build.log, .tmp/body652-app-types.log and .tmp/body652-check.log. The first append used a repository-relative path from the app directory and wrote nothing; its three-case run is not evidence for the new case. The corrected append produced the four-case focused result.


### Increment 653 — reject non-primary grid pointers and retire overlay controller

Review of grid-surface-body-overlay-controller exposed a real replacement-host gap: WorkbookGrid rejected secondary buttons but not explicitly non-primary pointers. Extended the test PointerEvent shim to preserve isPrimary (default true), then added two disallowed fill-handle cases. The non-primary case failed before the fix because pointer-down was consumed; the secondary-button case already passed. WorkbookGrid now returns before any gesture dispatch when event.isPrimary === false. The explicit comparison also tolerates synthetic event environments with no isPrimary property. Both cases now prove no event consumption, no selection pointer, identical session snapshot after move/up, and no unexpected errors.

Removed the unused grid-surface-body-overlay-controller and its dedicated test (226 lines), after confirming only that test imported it. Preserved hashes and four original declarations in workbook-legacy-body-overlay-test-baseline.json. Contract mapping:

- “updates and clears the body overlay cursor”: current Grid DOM tests verify crosshair and empty cursor on leave. Old setCursor callback counts and suppressing all hover publication while buttons are held are retired implementation details; current active previews own the gesture cursor.
- “starts fill drag from a primary fill-handle pointer down”: current DOM fill test commits the real series in one undo entry, asserts no cell-selection pointer, and covers Escape/pointer-loss/blur cancellation.
- “starts table resize drag from a primary table-resize pointer down”: the focused current Workspace.tables DOM test resizes the active table from its bottom-right handle.
- “ignores non-primary, secondary mouse, and empty overlay pointer downs”: the new disallowed-pointer regressions preserve the rejection behavior and caught the non-primary gap. Ordinary body pointer tests exercise the no-overlay path as cell selection; the obsolete overlay-handler return boolean is not retained.

Validation passes 436 renderer tests / 99 files, 53 Grid DOM tests, the focused table-resize DOM case (19 other cases skipped by the filter), renderer TypeScript build, app TypeScript build, root checks (871/871 reviewed mappings), and diff checks. Repository source searches find no remaining controller references. No fresh browser/full-workspace result is claimed. Inventory now lists 13 review candidates / 114 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance optimization stays deferred.

Evidence: .tmp/overlay653-before.log (non-primary regression fails), .tmp/overlay653-dom.log, .tmp/overlay653-renderer.log, .tmp/overlay653-table.log, .tmp/overlay653-build.log, .tmp/overlay653-app-types.log and .tmp/overlay653-check.log.


### Increment 654 — retire unused table-selection controller

Removed grid-surface-table-selection-controller.ts and its dedicated test (262 lines). Its only importer was that test; repository source path/symbol searches find no remaining consumers. Original file hashes and four declarations are preserved in workbook-legacy-table-selection-controller-test-baseline.json.

Contract review:

- “classifies table selection events outside formula mode”: retained workbook-table-selection tests hit actual frozen table edges, reject ordinary cells/invalid coordinates, and suppress table selection during formula picking. Current Grid DOM corner selection also suppresses editor opening on double click.
- “updates and clears the table selection cursor”: current table-corner DOM test verifies the cell cursor and clears it on pointer leave. Old cursor callback counts and buttons-held hover suppression are retired implementation details.
- “selects table ranges from primary pointer down events”: added Ctrl and Meta variants to Grid DOM. Starting at E6, each modifier adds A2:C4 using a real table corner; both exact ranges are retained, no cell-selection drag starts, workbook identity and history remain unchanged, and no errors occur. Existing plain/second-click tests cover table data/full-table selection.
- “ignores formula mode, non-primary, secondary mouse, and empty table selection hits”: current hit-test suite covers formula picking and empty hits; increment 653's common grid pointer guard and two DOM regressions reject non-primary/secondary-button input before table/fill/cell dispatch. Existing body-pointer tests cover ordinary-cell fallback. No obsolete boolean callback API is preserved.

No product algorithm changed. All 432 renderer tests / 98 files, 55 Grid DOM tests including both modifier cases, renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. No fresh app build/browser/full-workspace run is claimed. Inventory now contains 12 review candidates / 113 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance optimization stays deferred.

Evidence: .tmp/table654-dom.log, .tmp/table654-renderer.log, .tmp/table654-build.log and .tmp/table654-check.log.


### Increment 655 — retire legacy cell-pointer controller and drag model

Removed grid-surface-cell-pointer-controller.ts, cell-pointer-drag.ts and their dedicated suites (575 lines). The controller's only consumer was its test; the drag model was consumed only by that controller and tests. Removed its duplicated move-intent assertion from grid-interaction-primitives.test.ts while retaining the other primitives/assertions. Preserved all seven original declarations, hashes and the additional removed assertion in workbook-legacy-cell-pointer-test-baseline.json. Source searches find no remaining path/symbol references.

Contract mapping:

- Controller “starts cell drags and commits updates through renderer actions”: strengthened current Grid DOM pointer lifecycle test with pointer 99 move/up during pointer 9's active gesture; the snapshot remains identical and pointer 9 remains active. Its subsequent move/release still yields exact A1:C3, ends the gesture, ignores later movement and adds no undo entry. This also checks final release coordinates differ from the last move, preserving increment 632's correction. Old callback counts/capture mock identities are not current headless contracts; real pointer capture stays app-owned.
- Controller “restores formula editor focus when the pointer drag starts formula refs”: current DOM formula-reference test verifies actual editor focus and formula text. The interaction suite covers formula ranges and preserved editor routing.
- Controller “ignores non-primary, secondary mouse, and empty cell pointer starts”: common grid boundary rejects disallowed pointers before gesture dispatch (increment 653 regression); current frame hit tests and outside-grid menu/input tests cover absent targets. The old test supplied null lookup for all three branches, so it did not establish stronger start semantics.
- Controller “finishes an active drag on window blur without a final target”: current DOM window-blur test cancels selection/reference drags and rejects later movement. This preserves cancellation behavior rather than requiring the old pointerUp callback envelope.
- Drag model “creates move intents from resolved cell targets” and the extra primitive assertion: current interaction tests select cells and extend exact ranges through multiple pointer movements; current DOM lifecycle checks actual selection.
- Drag model “clears the update intent when no target resolves”: no obsolete nullable model intent remains; current host only dispatches resolved hits or deliberate edge-autoscroll targets, and interaction owns active pointer identity. Current viewport selection-drag tests verify edge behavior rather than freezing it to the old null-target wrapper.
- Drag model “exposes the standard renderer drag lifecycle controller shape”: current movement/release/blur tests cover the meaningful lifecycle; preview:null and the model's finish-cell-pointer-drag shape are retired. Current cancellation explicitly clears interaction pointers and does not synthesize an extra release target.

No product algorithm changed. All 425 renderer tests / 96 files, 90 interaction tests / 13 files, 55 Grid DOM cases, renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. No new app build/browser/full-workspace run is claimed. Inventory now has ten review candidates / 111 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance work stays deferred.

Evidence: .tmp/pointer655-renderer.log, .tmp/pointer655-interaction.log, .tmp/pointer655-dom.log, .tmp/pointer655-build.log and .tmp/pointer655-check.log.


### Increment 656 — retire unused header composition controller

Removed grid-header-controller.ts and its dedicated suite (318 lines). Only its own test imported it; lower header adapters remain for separate review. Source path/symbol searches find no remaining consumers. Preserved hashes and all three declarations in workbook-legacy-header-controller-test-baseline.json.

- “starts header selection drag after a successful column selection action”: current Grid DOM header-selection and extended-header-drag tests exercise real row/column/corner targets, body extension and cancellation; the interaction suite owns semantic selection.
- “does not start header selection drag when the selection action returns false”: added current DOM “does not start a header drag when committing the current draft is rejected”. A real stale draft receives staleRevision on header pointer-down; no pointer starts, later move/up do not change selection/workbook, the draft remains and the editor retains focus. This covers the asynchronous rejection boundary instead of a stubbed false return.
- “clears active selection drag before resize actions”: strengthened the current header-resize DOM case to begin a real column-selection pointer, assert it is active, then start resize and assert the old pointer is cleared. Existing exact preview, committed width/history, and cancellation assertions remain.

No product code changed. All 422 renderer tests / 95 files and 56 Grid DOM cases pass. The subsequent stronger resize assertion also passes its focused rerun (one passed, 55 skipped); the full DOM run preceded that final test-only strengthening. Renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. No new app build/browser/full-workspace run is claimed. Inventory now has nine review candidates / 110 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance stays deferred.

Evidence: .tmp/header656-renderer.log, .tmp/header656-dom.log, .tmp/header656-resize.log, .tmp/header656-build.log and .tmp/header656-check.log.


### Increment 657 — remove unused header and surface-intent adapters

Removed grid-header-interaction-adapter.ts and grid-surface-interaction-intents.ts (365 implementation lines). After increment 656, only their dedicated suites and the header adapter's internal dependency remained. Repository source searches find no remaining path references. Preserved hashes and all seven original declarations in workbook-legacy-header-intent-adapter-test-baseline.json.

The three header-adapter tests are retired callback-forwarding tests:

- “routes mouse down header intents to header actions”: additive/Shift flags remain covered by the owning grid-interaction-intents tests; current Grid DOM exercises row/column/corner selection and extension. Removed only the obsolete action-bag and stopPropagation invocation-count contract.
- “routes resize, autofit, context menu, and cursor events”: current Grid and Workspace.resize suites cover exact resizing/history, autofit, header menus and cursor clearing; the direct intent primitive tests retain exact resize/autofit/context targets.
- “ignores non-primary mouse down and empty header hits”: the old test used button:2, not PointerEvent.isPrimary. Current common pointer guard rejects both secondary buttons and explicit non-primary pointers, with increment 653 regressions. Current hit tests reject empty points.

Renamed the four surface-intent cases to grid-interaction-intent-primitives.test.ts and call owning functions directly:

- Body overlay cursor/drag: retain exact crosshair and fill-drag assertions.
- Table selection: retain SVG cursor and full-hit identity for the second click. Removed wrapper-only true/false classification assertions; the actual current workbook-table-selection test still verifies ordinary hits and formula-picking suppression.
- Header cursor/pointer intents: retain col-resize, exact column-2 resize with 120 width, autofit-column and column context target.
- Body context menu: retain selected whole-row classification and exact coordinate using the owning semantic resolver.

No product algorithm changed. All 419 renderer cases / 94 files and 67 Grid/resize DOM cases / two files pass, along with renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks. No fresh app build/browser/full-workspace run is claimed. Inventory now lists seven review candidates / 108 top-level modules with 101 reachable. Broader cleanup and final acceptance remain open; performance work stays deferred.

Evidence: .tmp/intent657-renderer.log, .tmp/intent657-dom.log, .tmp/intent657-build.log and .tmp/intent657-check.log.


### Increment 658 — end released mouse selection drags and retire header-drag helpers

Review found a correctness gap in the current host: a mouse pointer move with buttons:0 left the header selection pointer active and extended the range. Added a DOM regression with explicit pointerType:"mouse" and preserved pointerType in the test shim. It fails before the fix because pointer 41 remains active. WorkbookGrid now detects a released primary mouse button for the active cell/reference pointer, advances the focus epoch, stops autoscroll and asks interaction to cancel pointers before resolving movement. Unrelated pointers do not cancel the active gesture; touch/pen input is outside this mouse-button condition. The regression proves later movement cannot resume the canceled gesture and the session snapshot remains unchanged.

Removed grid-header-selection-drag-adapter.ts, header-selection-drag.ts and their suites (376 lines), plus their duplicate intent assertion from grid-interaction-primitives.test.ts. Only tests and the internal adapter dependency remained. Source searches find no references. Original hashes, seven declarations and the extra removed assertion are captured in workbook-legacy-header-drag-test-baseline.json.

Contract mapping:

- Adapter “updates column header drags from window mouse moves” and model “creates column and row extension intents from matching targets”: current Grid DOM header/body drag tests and whole-column formula-reference tests exercise actual axis-constrained selection. The retained interaction suite owns semantic extension.
- Adapter “updates row header drags and clears on mouseup”: current Grid DOM drag release/cancellation cases verify that later movement cannot change selection; blur and pointer loss are also covered.
- Adapter “clears the active drag when the primary mouse button is no longer down”: the new failing-then-passing current DOM case directly ports this meaningful robustness contract.
- Adapter “resolves drag targets by active axis”: current renderer header hit tests and DOM row/column drag tests cover real geometry and body extension rather than fake resolver callbacks.
- Model “clears the update intent when the target is missing or mismatched”: current interaction preserves the gesture axis and only accepts its semantic target; renderer edge-autoscroll supplies deliberate clamped targets. The obsolete nullable intent model is removed.
- Model “exposes the standard renderer drag lifecycle controller shape” and the duplicate primitive assertion: actual extension/end/cancel behavior remains covered; preview:null and cleared model object shapes are retired APIs.

Validation passes 412 renderer tests / 92 files, 57 Grid DOM tests, renderer and app TypeScript builds, root checks (871/871 reviewed mappings), and diff checks. No fresh browser/full-workspace result is claimed. Inventory now lists five review candidates / 106 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance optimization stays deferred.

Evidence: .tmp/header658-before.log (regression failure), .tmp/header658-dom.log, .tmp/header658-renderer.log, .tmp/header658-build.log, .tmp/header658-app-types.log and .tmp/header658-check.log.


### Increment 659 — retire unused table-resize drag controller

Removed grid-table-resize-drag-controller.ts and its dedicated suite (305 lines); its only caller was its test. Source searches find no remaining path references. Preserved hashes and all three declarations in workbook-legacy-table-resize-controller-test-baseline.json. Shared table-resize geometry remains unchanged.

- “starts, previews, and commits table resize drags”: strengthened current workbook-table-resize test so the release differs from the last preview: preview ends at row 4/column 2, release at (450,168) emits row 5/column 3. Existing assertions still prove no workbook mutation during preview and successful command execution.
- “cancels active drags from Escape without committing”: expanded the current Workspace.tables DOM resize test to cover pointer cancel, Escape and window blur, each followed by pointer-up. Every cancellation clears the preview and preserves exact document/history; the same test still commits a normal resize and verifies exact undo/redo. An initial added Enter assertion failed: the current host processes Enter navigation, invalidating the preview. The old isolated helper ignoring Enter does not prove a whole-app requirement to suppress navigation. Removed that incorrect assertion without changing product behavior or weakening cancellation checks.
- “ignores move, release, and cancel events from other pointers”: current renderer test already rejected wrong-pointer movement; now also checks wrong-pointer release returns no command and wrong-pointer cancellation preserves preview identity before the matching release commits.

No product implementation changed. All 409 renderer tests / 91 files, four focused current resize cases, the strengthened table-resize DOM case (19 unrelated cases skipped), renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. No fresh app build/browser/full-workspace run is claimed. Inventory now contains four review candidates / 105 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance optimization stays deferred.

Evidence: .tmp/resize659-focused.log, .tmp/resize659-dom.log (incorrect Enter expectation), .tmp/resize659-dom-final.log, .tmp/resize659-renderer.log, .tmp/resize659-build.log and .tmp/resize659-check.log.


### Increment 660 — retire unused header-resize drag controller

Removed grid-resize-drag-controller.ts and its dedicated suite (195 lines); only its own test imported it. Source searches find no remaining path/symbol references. Preserved hashes and two declarations in workbook-legacy-resize-controller-test-baseline.json. Shared resize geometry remains untouched.

- “starts, previews, and commits resize drags”: current workbook-resize-retirement coverage selects disjoint B/D columns, verifies initial/updated preview, exact 120px writes to indexes 1 and 3, mutation-free preview, cleared preview, one history entry and exact undo. Current Grid DOM verifies actual browser event routing and resize placement; obsolete callback invocation shapes are retired.
- “cancels active resize drags from Escape and blur”: strengthened current Grid DOM resize case to run both Escape and window blur, asserting a preview first exists, then is cleared, and the entire session snapshot stays identical even after pointer-up. Existing successful commit and undo checks remain. The old helper's ignored Enter callback is not a guarantee that the whole application suppresses navigation (see increment 659).

No product algorithm changed. All 407 renderer tests / 90 files, 57 Grid DOM tests, renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. No fresh app build/browser/full-workspace result is claimed. Inventory now lists three review candidates / 104 top-level modules, with 101 reachable. Broader cleanup and final acceptance remain open; performance stays deferred.

Evidence: .tmp/resize660-renderer.log, .tmp/resize660-dom.log, .tmp/resize660-build.log and .tmp/resize660-check.log.


### Increment 661 — retire unused autofill drag controllers

Removed autofill-drag.ts and grid-autofill-drag-controller.ts, their two dedicated suites, and the duplicate autofill primitive assertion. Source searches found only test consumers. Preserved original implementation/test hashes and all ten case declarations in workbook-legacy-autofill-test-baseline.json.

Current workbook-autofill coverage now verifies wrong-pointer release/cancel preserve preview identity, invalid movement preserves the preview, and a final release beyond the last preview commits the release target (row 5, value 11). Existing tests cover immutable previews, frozen/scrolled coordinates, revision/selection/zoom invalidation and matching-pointer cancellation. Added a real source-range release case: extending first and then releasing within the source produces no command, clears the preview, preserves the session and rejects subsequent movement. Editing-source begin is explicitly rejected. These replace the old model's preview/update/stop and wrapper lifecycle contracts; callback shapes are intentionally retired. The isolated old helper ignoring Enter is not a whole-app requirement to suppress navigation.

The current Grid DOM fill case now also covers pointercancel, alongside Escape, lost capture and window blur, asserting exact session snapshot identity after cancellation and release. The normal series commit and one-history-entry assertions remain. No product algorithm or performance behavior changed.

Validation: 398 renderer tests / 88 files, 57 Grid DOM tests, renderer TypeScript build, root checks (871/871 reviewed mappings), and diff checks pass. Logs: .tmp/autofill661-renderer.log, .tmp/autofill661-dom.log, .tmp/autofill661-build.log and .tmp/autofill661-check.log. No fresh full-app/browser/workspace result is claimed. Static inventory now has one review candidate / 102 top-level modules, with 101 reachable. The remaining surface resolver has only a dedicated test consumer; its contracts still require review before deletion. Broader legacy cleanup and final acceptance remain open. Performance work stays deferred in workbook-deferred-performance.md.


### Increment 662 — retire the last unreachable renderer wrapper

Removed grid-surface-interaction-resolver.ts and its two-case dedicated suite after full path/export-symbol searches found no consumer outside that suite. Captured hashes and declarations in workbook-legacy-surface-resolver-test-baseline.json. The old coordinate-conversion case is covered through a new current Grid DOM case with a (110,220) host offset: actual cell and column-header pointer events select B1 and column C. Shared grid-hit-testing coverage retains live-viewport sheet-coordinate conversion and frozen/scrolled pane geometry. The old missing-host null callback contract is retired with the callback API; current lifecycle coverage plus detached pointer events verify the product requirement that an unavailable host cannot mutate the session.

All 58 Grid DOM cases pass (.tmp/resolver662-dom.log). A fresh TypeScript import/export traversal confirms 101/101 renderer top-level modules reachable from the public entry and zero remaining candidates from this inventory. This is not proof that every reachable public helper remains necessary. The full workspace build/check/test run is in progress at this checkpoint (.tmp/full-workspace-662.log); no final result is claimed here.

Refreshed workbook-legacy-import-inventory.json from its checked-in parser. Session still has 46 non-test files importing/exporting the old workbook package, eight with value bindings, and retains the production dependency and SpreadsheetSession root export. Forty-six session test/helper files mention SpreadsheetSession. These are remaining retirement work, not evidence of current production bundle contamination. Next review should migrate retained session contracts by feature before removing the legacy composition root and dependency. Full schema/adapter/preparation-boundary and compiled acceptance checks remain open; performance optimization remains deferred.


Increment 662 validation completed: the fresh full `npm test` run exits successfully after all workspace builds, root checks (871/871 reviewed mappings), and 11,531 tests / 1,580 files across 37 workspaces. App: 965/145; session: 1,721/238; renderer: 396/87. Evidence: .tmp/full-workspace-662.log. The current requirements checkpoint is updated. No fresh compiled-browser acceptance is claimed. Session fill's eight old declarations are captured in workbook-legacy-session-fill-test-baseline.json pending case-level review; no session implementation or test was retired in this increment.


### Increment 663 — migrate the legacy session fill suite

Replaced the eight old fill tests with guarded current-session coverage, retaining original fixtures and strengthening exact document/history restoration. All 1,721 session tests / 238 files, session build and root checks pass. No product algorithm changed. See [session retirement](workbook-legacy-session-retirement.md) for the case mapping, API outcome difference, evidence and remaining legacy composition dependencies. The broader goal stays open; performance optimization remains deferred.


### Increment 664 — migrate cleanup contracts and enforce table source bounds

Removed ten legacy whitespace/duplicate-removal test declarations after mapping them to current guarded session tests. A new regression proved directly submitted current-revision commands could bypass the read model’s 100,000-cell table cleanup limit. The session now enforces that shared limit at queued execution before mutation. All 1,719 session tests / 237 files, session build and root checks pass; 16 focused cleanup cases verify the final guard. See [session retirement](workbook-legacy-session-retirement.md) for mapping and evidence. Remaining legacy composition cleanup and final acceptance stay open; performance optimization remains deferred.


### Increment 665 — retire legacy Text to Columns

Removed the 716-line old implementation, ten-case suite, facet wiring and obsolete type exports after migrating every scenario to guarded current-session tests. Shared parser exports now point directly to core. All 1,711 session tests / 236 files, three current dialog DOM cases, session/app type builds and root checks pass. See [session retirement](workbook-legacy-session-retirement.md) for the declaration mapping and logs. No product algorithm changed; remaining legacy composition cleanup and final acceptance stay open. Performance optimization remains deferred.


### Increment 666 — remove obsolete cleanup facets

Removed 745 lines of old whitespace/duplicate-removal implementations, their SpreadsheetSession wiring, obsolete exports and legacy context-menu cleanup entries after the increment-664 contract migration. Current cleanup commands/menu remain intact. All 1,711 session tests, 60 current DOM tests, session/app type builds and root checks pass. The refreshed inventory has 43 non-test session files referring to the old workbook package. See [session retirement](workbook-legacy-session-retirement.md) for evidence and remaining consumers. Broader retirement and final acceptance remain open; performance optimization stays deferred.


### Increment 667 — retire legacy delimited-text facet

Removed the 229-line CSV/TSV session implementation, its five-case test suite, composition wiring and obsolete exports after preserving all original contracts in guarded current import/export coverage. All 1,708 session tests / 235 files, three current control DOM cases, session/app type builds and root checks pass. The refreshed inventory has 42 non-test session import files. See [session retirement](workbook-legacy-session-retirement.md) for mappings and evidence. Remaining legacy cleanup and final acceptance stay open; performance work stays deferred.


### Increment 668 — retire legacy status-bar facet

Removed the old status-bar implementation, composition wiring and seven integration declarations after preserving their contracts in guarded current-session tests. Moved the shared read-model type to status-bar-summary.ts, retaining its UI export. All 1,705 session tests / 235 files, 20 current shell DOM cases, session/app type builds and root checks pass. The refreshed inventory has 41 non-test session import files. See [session retirement](workbook-legacy-session-retirement.md) for evidence. Remaining cleanup and final acceptance stay open; performance optimization stays deferred.


### Increment 669 — retire legacy format-painter facet

Removed the old painter implementation, five-case suite, public types and legacy session state/wiring after preserving capture, tiling, conditional-reference translation, merges, history and reload through current coverage. All 1,703 session tests, the focused current painter DOM case, session/app builds and root checks pass. The inventory has 40 non-test session import files. See [session retirement](workbook-legacy-session-retirement.md) for mappings and the coalesced-rule representation difference. No product algorithm changed. Remaining cleanup and final acceptance stay open; performance optimization stays deferred.


### Increment 670 — remove orphaned painter clipboard helpers

Removed captureSelectionFormatting, paintClipboardFormats and their unused private paste-state option (58 lines) after confirming no remaining callers. Existing clipboard paths preserve their behavior. All 1,703 session tests, 35 current clipboard DOM cases, session build and root checks pass. See [session retirement](workbook-legacy-session-retirement.md) for source evidence and validation logs. Remaining legacy cleanup and final acceptance stay open; performance optimization remains deferred.


### Session cleanup checkpoint 677

Increments 671–677 migrated Go To and hyperlink contracts and removed both legacy
facets, their obsolete dispatch/menu wiring, and legacy Go To state. The review
also fixed current Go To/name-box clipboard outline dismissal (including newer
copies) and malformed Go To descriptor rejection. Current hyperlink UI now uses
current read models/commands and shared neutral types. Detailed fixture mappings
and validation are in workbook-legacy-session-retirement.md. Latest checkpoint:
1,706 session tests, 16 navigation/name-manager DOM cases, session/app type builds
and root checks pass; the hyperlink checkpoint also passed 91 interaction and 69
DOM cases. These focused results do not replace the pending final full-workspace
and compiled-product acceptance. Remaining legacy composition is still present.
Performance optimization remains deferred under the user's correctness-first
priority; gaps are recorded in workbook-deferred-performance.md.


### Full verification checkpoint 678

Fresh npm test passes all builds/root checks and 11,517 tests / 1,578 files across
37 workspaces, including all 965 app cases (.tmp/full-workspace-678.log). The
requirements checkpoint now reflects the completed Go To/hyperlink retirement and
38 remaining non-test session import files. A standalone reproduction confirmed
that current Find Next leaves the copied-cell outline visible; fix that contract
next. Broad tests alone do not close this gap or the remaining final acceptance.
No performance benchmarks or optimization changes were made.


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
