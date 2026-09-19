# Legacy workbook retirement inventory

Current scope (2026-09-12): the user explicitly does not require migration from
old native formats. Earlier requirements in this historical inventory to retain
native v0/v1 compatibility or legacy browser-save migration are superseded.
Retirement should preserve current-format saves and the final product behavior;
old-native compatibility must not delay it.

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
