# Legacy workbook retirement inventory

Current scope (2026-09-12): the user explicitly does not require migration from
old native formats. Earlier requirements in this historical inventory to retain
native v0/v1 compatibility or legacy browser-save migration are superseded.
Retirement should preserve current-format saves and the final product behavior;
old-native compatibility must not delay it.

## Current retirement checkpoint — 2026-09-22

All former `Spreadsheet` host DOM cases have moved to current-workspace coverage.
The guarded Pivot suite has 29 current-host cases; the last legacy Pivot file and
the now-unreferenced 536-line `spreadsheet-dom-test-harness.tsx` are removed.
The shared current `grid-canvas-dom-test-harness.ts` remains in use.

The rich system-clipboard application leg now mounts the compiled current app.
Its native WebKit run verifies relocated formulas, bold formatting, recopy and
context paste while restoring the original clipboard. The fixture pages share
one test origin with the compiled app to avoid a cross-origin paste prompt;
only fixture/module requests are proxied to Vite. The obsolete legacy HTML/React
fixture and its now-unreferenced 385-line `Spreadsheet.tsx` host are removed.
The now-unreachable UI dependency set has also been removed: 157 modules and
21,664 lines. Legacy store/session unit tests, benchmarks, browser helpers,
test-retained UI wrappers/types and package exports still require reachability
and replacement-coverage review.
The dependency inventory below tracks direct legacy package imports, not this
full application module graph.

Current UI modules no longer directly import the legacy spreadsheet store,
runtime or session-runtime binding. Chart and conditional-format presentation
contracts are separated from the removed legacy hooks. The unused Zustand store,
its private types and old split-pane preference helper are removed, along with
the Zustand dependency. All 940 app tests still pass. Current UI settings
persistence remains app-owned; legacy package types, store tests, browser helpers,
benchmarks and exports still require retirement review.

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

Current direct references after removing the generic IO dependency:

| Responsibility | Files | Type-only declarations | Declarations with value syntax |
| --- | ---: | ---: | ---: |
| App consumers | 1 | 1 | 1 |
| Session consumers | 46 | 42 | 8 |
| Native format and migration | 0 | 0 | 0 |
| XLSX adapter | 0 | 0 | 0 |
| Tests, benchmarks and fixtures | 104 | 7 | 97 |

One file may contain multiple declarations. Production references remain in the app and session manifests. Native
format, XLSX adapter, interaction and the replacement runtime reference the legacy workbook
only through development dependencies and tests.
Transitive session dependencies still prevent treating interaction as fully
independent of the legacy implementation.

The remaining production app value import is the legacy store runtime. The Pivot
worker and executor now import their transport and computation contracts directly
from `@msheet/pivot`. Transport implementation and its three tests moved out of
the legacy engine; a compatibility re-export preserves existing consumers.
The worker regression uses a real browser worker, verifies grouped values and
grand totals, and proves request/response dataset reuse without loading the app.
Worker construction and message-deserialization failures now use the existing
synchronous fallback. The default production host no longer initializes the store; its source and
legacy consumers still require retirement. The session value imports are in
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
