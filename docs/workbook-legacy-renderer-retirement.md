# Legacy renderer retirement

The public createGridRuntime compatibility wrapper is removed in increment 623.
The current public renderer entry has a regression guard against loading the old
grid-runtime module. Increment 624 removes the last non-test type dependency:
GridRendererWindowState now declares its two fields against GridWindowModel in
its owning module instead of importing the legacy runtime's equivalent type.

The 3,995-line internal runtime and its remaining 871-line main test suite are
removed in increment 634. No production or test implementation imports remain.
The original 41 main-suite declarations are accounted for by the mappings below;
workbook-legacy-renderer-test-baseline.json retains original titles, locations and
hashes. Several private scheduler/cache contracts are explicitly deferred for
performance review rather than claimed equivalent. Current scrollbar thumbs are
persistent; the old timed hide overlay is intentionally not reproduced.

Increment 635 removes five orphan runtime helpers and their 16 reviewed test declarations.
Other renderer/session compatibility modules still require reachability/coverage review.
The broader renderer/session retirement and final stability audit are unfinished.

## Initial selection and unmeasured viewport — increment 624

Two original declarations move to current workbook-initial-viewport.test.ts:

- Initial selected D4 in a 4×4 sheet with 100-pixel columns, 24-pixel rows and a
  260×160 viewport reveals at scrollLeft 190 / scrollTop 0. Repeated frames retain
  the same scroll snapshot; the selected cell is within the visible cell area.
- A zero-height measurement does not reveal a changed selection. Coverage expands
  to zero width and the app's provisional 1×1 size, then verifies that a valid
  measurement completes the pending reveal. An explicitly supplied initial offset
  of 70 remains unchanged.

Both literal behavioral ports initially fail in the current viewport controller.
It now retains a pending reveal until usable cell area exists and honors explicit
initial offsets and per-sheet restored positions. The first fix checks only
positive dimensions; compiled navigation exposes that this incorrectly scrolls
at the app's temporary 1×1 size, shifting B-column and C3 pointer targets. The
retained fix checks space beyond headers, and the 1×1 regression joins the
headless tests. The removed legacy declarations are the initial-session reveal
and zero-sized measurement cases only; the other direct reveal/focus cases remain.

This is correctness work. No scheduling/performance target is changed. Full
validation evidence and any limits are recorded in the cutover audit.


## Selection focus and split restoration — increment 625

Three declarations move to guarded workbook-viewport-retirement.test.ts. Both the
legacy grid-runtime module and root session entry throw if accidentally loaded.

- Direct reveal keeps A1 stable without publication, then moves D4 into view in
  the original 4×4, 260×160 setup at exactly scrollLeft 190 / scrollTop 0 with one
  viewport publication.
- Shift extension uses the original 20×4, 260×100 setup. Two groups of five actual
  session navigation commands produce focus A6 then A11, monotonically reveal
  further rows, retain the A1 active anchor, and leave unrelated frames stable.
  The old test faked five-row jumps in a callback; the replacement uses real
  navigation. Its old private scheduler callback count is not a current API
  contract. Dedicated coalescing declarations remain pending in the legacy suite.
- Split restoration retains the 100×30, 500×300 setup, vertical ratio 0.5, right
  pane point (420,100) and 1,000-pixel wheel input. The right pane scroll exceeds
  900, the second sheet has no split, stale previous-sheet options are exercised
  in both directions, and returning restores both right-pane ownership and exact
  pane/viewport scroll positions.

All migrated assertions pass without production changes. The combined renderer
suite passes 544 cases before deleting the three original declarations. Final
validation passes 541 cases / 118 files, renderer build and root checks. Thirty-six
main-suite declarations and the helper suites remain under review.


## Preview publication and cancellation — increment 626

Two declarations move to guarded workbook-preview-retirement.test.ts. Current
renderers own real drag previews instead of arbitrary legacy setter calls. The
original table-1 A1:C3 resize bounds and A1:A3 fill bounds are retained. Each case
subscribes to preview publications and rebuilds the current frame mechanically,
verifies changed overlay commands, repeats the same pointer position and observes
identical preview identity with no extra publication, then cancels and verifies
null preview and restoration of the original overlay commands. Workbook/session
snapshot identity remains unchanged throughout. Fixtures unsubscribe and dispose.

The legacy setters returned false for equivalent previews; current move returns
whether the pointer is handled, so duplicate suppression is verified directly by
publication count and snapshot identity. The current preview is deliberately
owned/immutable rather than identical to a caller-supplied arbitrary object.
Neither API representation change relaxes the visible bounds or no-op behavior.

All 543 old-plus-new renderer cases pass before removing the two legacy copies.
Final validation passes 541 cases / 119 files, renderer build and root checks.
No production changes were needed. Thirty-four main-suite declarations and the
helper suites remain under review.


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


## Event binding review — increment 630

Six old callback-bag declarations are retired against current product coverage:

- Canvas surface routing/cursor: WorkbookGrid DOM tests exercise body selection,
  editing, table/fill/header gestures and context menus. The current canvas is a
  mechanical child; root React events and renderer-derived cursor state replace
  attachSurfaceController and its arbitrary cursor string.
- Root/global routing: selection/reference drag release and cancellation, edge
  animation cleanup and the new window-blur regression cover gesture lifetime.
  Browser pointer capture replaces the old document mouse/pointer callback bag.
  The remaining gesture-specific legacy cases still await individual review.
- Scroll routing: real wheel and scrollbar page/drag hit testing, pane scrolling,
  Ctrl-wheel pass-through, and native wheel listener removal on unmount replace
  the old mock event arrays and attachScrollInteractionController API.
- Keyboard/clipboard routing: actual grid navigation, replacement-session routing,
  and child input copy/cut/paste pass-through replace arbitrary blocked-event flags.
- Session clipboard handler assembly: workbook-text-copy-event and
  workbook-text-paste-event tests verify text, captured formula markers, copy/cut,
  compatible/native rich flavors, fallback text and default prevention. Their
  validated data flow replaces an unconstrained fake MIME/payload callback. The
  existing grid DOM tests cover actual native copy/cut/paste dispatch.
- Viewport measurement: the current WorkbookWorkspace DOM test measures 600×300,
  reacts to a 320×180 ResizeObserver update, disconnects once, and ignores a late
  resize. The old root-handle replacement/window-resize callback count is private
  to the retired runtime; current host rebinding and canvas remount coverage is
  recorded in increment 629.

This review exposes a current bug: window blur cancels resize/fill/table previews
but leaves selection/reference pointer state and edge auto-scroll alive. The
current grid now stops pending animation, invalidates pending pointer completion,
clears controller pointers and cancels scrollbar/resize state on blur and cleanup.
The new regression first fails with one pending animation after blur, then passes;
later movement cannot change the saved selection or formula draft and creates no
history. The additional routing test verifies current-session keyboard dispatch,
child input isolation and native wheel listener teardown. Detailed final validation
is recorded in the cutover audit. Performance remains deferred.


## Host assembly and deferred interaction scheduling — increment 631

Three old assembly tests are removed after reviewing their assertions:

- `syncs host state through the runtime`: assembling arbitrary keyboard, pointer
  and virtual-scroll callback bags and toggling the editing flag no longer exists.
  Current WorkbookGrid DOM coverage exercises native key/pointer/wheel routing,
  editor focus during editing, return to grid focus on commit/cancel, and listener
  teardown. The fake wheel result 12/34 was callback forwarding, not a geometry
  requirement. Actual scroll/hit-test alignment is covered by current grid tests.
- `creates and syncs the interaction system from the runtime renderer model`:
  identity of an injected header object and detaching it via a null system are
  obsolete APIs. Current session selection/frame derivation, header/body gestures
  and rebinding/unmount isolation have direct coverage (increments 628–630).
- `assembles and syncs the interaction system from host actions`: current header
  tests verify row, column and whole-sheet selection plus drag extension; editing
  and lifecycle tests verify focus and event cleanup. The old assertion calling a
  fake selectColumnHeader(0,4,false,false) is replaced by actual selected bounds.

The body overlay cursor case moves to WorkbookGrid.dom.test.tsx: real content 1
in A1 makes the fill target available; the original point (149,47) sets crosshair,
leaving resets the cursor, and the exact session snapshot remains unchanged.
The current root owns the inherited browser cursor rather than mutating canvas
style through a body-handler callback bag.

Two old interaction-frame coalescing tests are retired as explicitly deferred
performance obligations. Their scheduler retained an old model until one queued
callback, with fake arrow handlers changing column widths and duplicate pointer
invalidations sharing a callback. The current path has functional coverage for
repeated arrow input, visible selection focus, pointer completion and cancellation,
but equivalent publication counts/intermediate-model retention are not claimed.
The baseline preserves their identities, the pre-removal local backup retains
bodies, and workbook-deferred-performance.md records the later measurement work.
No scheduler or performance optimization is introduced.


## Final release coordinates and table corner behavior — increment 632

The old cell-pointer lifecycle case is ported to the current DOM host with its
original pointer 9, Shift modifier and A1/B2/C3 coordinates (51,25), (151,49),
(251,73). It exposes a real gap: the current release handler reused the last move
point, leaving selection at B2 when release occurred at C3. The handler now uses
the release event's coordinates before completing the pointer. The retained test
requires A1:C3, cleared pointer state, no movement after release and no history.

Five synthetic body/header/formula-header drag fixtures omitted coordinates on
release and therefore represented a release at (0,0). They now pass their intended
last coordinates explicitly; expected selected ranges/formula text are unchanged.
The test change does not special-case zero coordinates in production.

Two table-selection declarations combine in a current DOM test using a real
A1:C4 table and original corner point (51,25). Hover shows cell cursor, pointer
down is consumed and selects A2:C4, focus returns to the grid, double-click is
consumed without an editor, workbook/history are unchanged and leave clears the
cursor. This replaces callback-count assertions with real selection and editing
state. Only these three old declarations and the unused table-pointer fixture
helper are removed. Remaining drag/resize/focus cases still await review.


The broad app rerun also exposes a pre-existing report-filter focus regression:
committing a filter rebuilds an equivalent selection object. The menu's identity
comparison treats this as navigation and discards its owner before focus can be
restored. A focused rerun and temporary diagnostic capture confirm this sequence.
The retained fix moves selection validity to the session read-model layer via
isWorkbookPivotReportFilterSelectionCurrent: same sheet and equal active cell/range
contents remain valid, as does navigation within the same report. Another sheet
or changed selection outside the report invalidates it. Unit assertions and the
existing filter clear/focus/history DOM case cover this; the app no longer derives
that selection rule itself. Temporary diagnostic logging is removed.


## Drag commands, resize and editor focus — increment 633

Six declarations are reviewed and retired:

- Autofill preview/commit is covered by current workbook-autofill tests and the
  current grid DOM series gesture: the painted handle starts a real 1/3 series,
  preview leaves the workbook unchanged, release writes 9 at A5 in one history
  entry, and Escape/pointer loss/blur cancel. The old fixture supplied its own
  diagonal A1:C3 plan and merely checked a D4 callback. That fake plan is not
  asserted as a supported two-axis autofill algorithm; current semantic planning,
  command destination, exact values and cancellation are tested directly.
- Table resize is covered by current workbook-table-resize and grid DOM tests:
  both-axis previews, exact emitted range, no premature write, one commit,
  undo, invalid/stale revisions, cancellation and stationary edge auto-scroll.
  The old fake table callback is replaced by an actual resized table.
- Formula-reference focus moves to a DOM test: a real =SUM( draft accepts A1,
  keeps the editor focused, and its DOM caret agrees with session editing state.
  The first attempted fixture selected text in a complete formula; current
  reference picking intentionally requires an active pick or an operator at the
  end, so this is corrected to a valid reference-picking draft. The old arbitrary
  selection 2–5 with mocked isFormulaMode=true is not claimed as a supported
  selected-text replacement contract.
- Header cursor/selection uses the current grid test: the original (150,8)
  boundary shows col-resize and leave clears it. Existing real row/column/corner
  selections and header drag extension replace callback/focus-count assertions.
- Header resize moves to guarded workbook-resize-retirement.test.ts, retaining
  the original 4×4/260×160 geometry, disjoint B/D selection, x250→270, 100→120
  labels and exact two 120-pixel column writes. Preview publishes begin/move/end,
  preserves the snapshot before commit, clears on release, emits only once, and
  restores both widths with one undo. The current guide clips at viewport x260
  and badge remains within the viewport, replacing the old offscreen line/badge.
- Auto-fit moves to the same guarded file: original Long value and custom
  measurement produce exactly 92 pixels, with one history entry and exact undo.

The renderer tests use the current session entry and reject loading the retired
runtime/root session. No production behavior changes in this increment. Eleven
unused legacy test helpers/event aliases are removed after the six declarations;
the remaining four declarations still keep the old runtime under review.


## Final main-suite review and runtime removal — increment 634

- Body double-click/context targeting moves to WorkbookGrid DOM coverage. The
  native pointer down/up sequence at original B1 point (151,25) precedes double
  click; the real B1 text opens focused in the editor and dismisses the old menu.
  Escape cancels editing, right-click selects B1 and opens Cell actions at the same
  point, and closing restores grid focus. Current menus initially focus their
  contents; the old fake immediate focusGrid callback is not a menu-focus contract.
- Generic sheet-overlay publication is replaced by current captured frames and
  renderer-owned preview subscriptions (increment 626), exact dimension preview
  publications (633), rendered grid overlays and host subscription teardown (629).
  The old aggregate sheetOverlayModel object and its deferred microtask identity
  are obsolete APIs, not new public requirements.
- Automatic row measurement correctness is covered by current row-height resolver
  tests and the rerun Workspace row-height-refresh DOM case: existing wrapped
  content, edits, font completion, exact history and unmount cleanup. The old
  unchanged-revision callback-count optimization is explicitly deferred.
- Scrollbar visibility uses the current persistent canvas thumbs. Inspected
  grid-viewport-canvas tests verify thumbs above the frame without painted tracks;
  current grid tests verify actual wheel/thumb interaction. The old 123ms hide
  timer and show/hide API are not reproduced, and this presentation difference is
  recorded separately from performance obligations.

Only the dedicated old suite imported the runtime after the public wrapper and
last production type edge had been removed. It and the runtime are now deleted.
Six test guards against the deleted path instead reject the legacy workbook engine;
the public renderer test still asserts createGridRuntime is absent. This removes
4,866 lines across the implementation and its remaining test support. Helper
modules retain their own suites until their separate review; no blanket deletion
of the similarly named formula runtime is made.


## Orphan runtime helpers — increment 635

Repository-wide imports confirm that host-state, publication, repaint,
session-frame and viewport helpers are referenced only by their dedicated tests.
All five implementations and suites are removed after the following review.
workbook-legacy-renderer-helper-test-baseline.json records every original test
name, line and hash, plus source and implementation hashes (16 declarations).

- **Host state (1):** attached handle/status bookkeeping belongs to the retired
  mutable host bag. Current WorkbookGrid lifecycle tests verify actual host mount,
  session rebinding, observer removal, unmount and no painting from old sessions.
- **Publication (5):** the new workbook-grid-viewport test preserves ordered
  listener snapshots: removing the second observer during publication still lets
  it receive that publication, but excludes it from subsequent changes; removing
  both prevents further callbacks. Current preview tests cover actual publication
  and cancellation; grid lifecycle tests cover detachment. Request coalescing and
  manual-flush microtask timing are obsolete scheduler APIs, with performance
  expectations deferred. The old overlay test deliberately expected a second
  deferred notification after a synchronous flush; this duplication is not a
  current product contract and is not reproduced.
- **Repaint (3):** current grid lifecycle coverage verifies actual painting,
  subscription replacement and no paint after unmount. Current painting uses React
  layout effects; old canRepaint/manualFlush/request/cancel queue methods are gone.
  Their private callback counts remain a deferred performance concern.
- **Session frame (4):** two new workbook-grid-window cases retain exact original
  boundaries: 3×3, column B 150 and row 3 height 40 gives columns 0/100/250/350
  and rows 0/24/48/88; changing B to 180 gives 0/100/280/380 while preserving the
  captured old geometry. The 2×2 fixture at zoom 1.5 gives columns 0/150/375 and
  rows 0/36/96; resetting zoom restores 0/100/250 and 0/24/64. Same-snapshot reuse
  is checked without asserting reuse across workbook mutations. Arbitrary caller
  grid-size/layout overrides and external cache objects no longer exist: durable
  sheet dimensions and captured workbook geometry are authoritative. Old zoom
  clamping to 0.5–2 is not reproduced; the current API accepts positive finite
  zoom and rejects invalid values, already covered by current tests.
- **Viewport (3):** rerun WorkbookWorkspace DOM coverage measures the real host
  from 600×300 to 320×180, disconnects its ResizeObserver and ignores late callbacks
  after unmount. Current viewport tests cover explicit initial size, unmeasured
  frames, local scroll preservation and geometry reconciliation. Window-resize
  binding, fallback getters, silent apply flags and resetting a disposed helper
  to zero are retired internal APIs, not additional current host requirements.

Before deletion, all 516 renderer cases pass with the three added current tests.
After deletion, all 500 renderer cases / 116 files pass, alongside 16 focused app
DOM cases, renderer build, app TypeScript check and root checks (871/871 mappings).
This removes unreachable helpers only; no fresh browser or full workspace run is
claimed. The broader migration and the increment 632 intermittent PivotChart
panel-open observation remain open.


## Final private runtime event types — increment 636

Repository-wide path and symbol searches find no importers of
`grid-runtime-event-target.ts` or its listener, options, event target and global
provider aliases. This final 27-line private type-only module is removed. It has
no runtime behavior or dedicated suite to migrate. Renderer build and root checks
pass; shared grid-renderer-session compatibility remains a separate open review.


## Current window ownership and public adapter removal — increment 637

The current window imports no legacy grid-renderer-session values or types.
WorkbookGridWindowOptions and WorkbookGridWindowInput are defined by the current
renderer; its overscan remains exactly 240×96. The unused legacy layout function
is removed from both public renderer and app bridge exports. A public-entry guard
now rejects loading the legacy adapter, and the current window test verifies
explicit/default window options while keeping durable sheet dimensions authoritative.

The internal grid-renderer-session implementation remains under review, along
with renderer-runtime, resize-measurement and cell-source consumers. Its 23
original test declarations are retained in full and recorded with titles, lines
and hashes in workbook-legacy-renderer-session-test-baseline.json. No blanket
coverage-equivalence claim or deletion of these declarations is made here.

Validation: 501 renderer cases, both renderer/app builds, root checks, and 32
compiled navigation/grid/Pivot cases (382 assertions). This is a dependency/old
API cleanup without performance tuning or behavior changes.


## Old resize measurement adapter — increment 638

The unreferenced grid-resize-measurement adapter and its five-case suite are
removed (685 lines). Original declarations are preserved in
workbook-legacy-resize-measurement-test-baseline.json. Their mapping is:

- Distant stored multiline cell: current real session retains 1,000×26 geometry,
  row 999/column D and exact 44-pixel height, committed atomically with the edit.
- Cleared automatic row: current test clears the expanded distant row, removes
  override/provenance and checks exact undo/redo. Default height is represented by
  no override, replacing the old mutable-map test's explicit 24-pixel write at row
  500. Current existing manual-minimum/history tests retain authored dimensions.
- Blank background-only formatting: current test verifies no height/provenance
  changes and no browser measurement.
- Ordinary single-line content: retains the original 10,000 rows/26 columns and
  exact absence of height/provenance changes. Private read-model scan counts are
  deferred performance contracts, not claimed identical.
- Large single-line font: current real format-size 24 retains exactly 41 pixels,
  included in the same batch/history entry as content, with clear/undo/redo.

Existing current header auto-fit and Workspace resize tests retain meaningful
measurement/commit coverage for the adapter's other untested exported functions.
The retired DOM measurement host has no callers; browser measurement remains in
apps/msheet. Validation passes 498 renderer cases, 12 app DOM cases, renderer build
and root checks. No implementation changes were needed for the current product.


## Orphan renderer model bundle — increment 639

The 312-line grid-renderer-runtime wrapper and 377-line suite are removed after
confirming their only caller is that suite. Both original declarations are
recorded in workbook-legacy-renderer-runtime-test-baseline.json.

1. **Post-input render/interaction bundle:** current workbook-frame-retirement
   checks original 4×4/260×160 geometry, shared frame/canvas and scrollbar identity,
   font-v1 cache key, A1 hit and scrolled B1 hit. Current header-resize tests cover
   the same header geometry. Current table/range filter overlays and validation
   overlays cover actual semantic read models and frozen/scrolled clipping.
   WorkbookGrid DOM tests cover open filter menus, command execution, context-menu
   placement and focus; lifecycle tests cover current host paint and replacement.
   The old nested bundle identities, grid-root test ID, opaque menu IDs and full
   sheet interaction-layer width string belong to retired adapter shapes. The
   current viewport host does not promise those shapes or reproduce a fake menu
   at a point outside its supplied viewport.
2. **Surface/root interaction model assembly:** callback/controller forwarding is
   replaced by explicit current controllers and app host wiring. Existing current
   autofill, header-resize and table-resize tests exercise actual previews,
   command emission, exact history, pointer identity and cancellation. Grid DOM
   tests exercise host events, blur cleanup and unmount behavior. No old callback
   bag is retained merely to satisfy its object-identity assertions.

All 496 renderer cases and 68 grid/lifecycle/validation DOM cases pass, as do
renderer build and root checks. Shared low-level canvas/layout/overlay helpers
remain. The legacy session/cell-source pair is now isolated from product code but
still requires its own 23-case session and cell-source contract review.


## Cell presentation review and hyperlink correction — increment 640

The old cell-source suite's three declarations are recorded in
workbook-legacy-renderer-cell-source-test-baseline.json and retained for now.
A real current-session test preserves Hello/red/left-aligned display, the =1+2
formula/value-3 distinction, and default hyperlink color/underline. An extended
check exposed forced underlining despite authored underline:false, in both canvas
and print. Both renderers now use the hyperlink default only when underline is
absent, preserving explicit formatting and strikethrough. This is an intentional
correctness improvement beyond the old default-only hyperlink test.

All 499 renderer tests, 73 grid/print DOM cases, seven compiled print cases, both
builds and root checks pass. The remaining session/cell-source adapter pair is
still retained; its complete contract mapping and removal remain unfinished.


## Isolated session/cell-source pair — increment 641

The two implementations and dedicated suites are removed (3,177 lines). A fresh
path/symbol importer review found only their mutual type/value dependencies and
their own tests. The former public-entry mock now rejects the root legacy session
entry, rather than referring to a deleted file. Original declarations remain in
workbook-legacy-renderer-session-test-baseline.json (23) and
workbook-legacy-renderer-cell-source-test-baseline.json (3).

The following session-suite mapping uses original declaration order:

| # | Original contract | Current evidence / disposition |
| --- | --- | --- |
| 1 | Resolved range/named-range dropdowns | Two new workbook-validation-list-overlay cases resolve E1:E2/Statuses into Open/Closed choices, execute Open, preserve captured overlay and undo exactly. This replaces an opaque read-model pass-through. |
| 2 | Context-menu lookup | WorkbookGrid DOM and lifecycle tests open actual Cell actions, place the menu, dismiss it and restore focus; null/opaque fake-kind forwarding belongs to the deleted adapter. |
| 3 | Active-sheet layout | workbook-grid-window tests cover authored sizes, hidden/filter rows/columns, active sheet, zoom, exact boundaries and captured geometry. grid-layout-metrics remains shared. |
| 4 | Border/display/render keys | Current canvas tests cover actual formatted values/colors/alignment; frame/grid browser coverage covers borders, merges and hidden/frozen geometry. JSON-stringified document-section keys are no longer an app contract. |
| 5 | Section reuse across selection | Correct frame content/captured ownership stays covered. Legacy border-key/table-array reference reuse is deferred performance behavior. |
| 6 | Within-frame cell-read reuse | Current canvas captured-source behavior remains covered; exact batch/read counts and private cache identity are deferred performance behavior. |
| 7 | Document-source reuse across selection | Current sources capture a semantic snapshot; the old mutable-session cache intentionally retained old isActive/isSelected flags. That cache object identity is not transferred as a correctness requirement. Current selection/clipboard frame tests check actual selection geometry. |
| 8 | Clipboard/formula highlights | workbook-grid-frame covers copied ranges through navigation and captured active-sheet formula references. |
| 9 | Conditional-format highlights | workbook-reference-highlights session tests and current grid-frame panel-reference tests cover owner sheet, frozen panes, editor precedence and captured references. |
| 10 | Fill model/spill anchor | workbook-cell-read-model session test resolves a selected spill child to its anchor and dimensions and retains captured ownership; current autofill tests cover editing suppression, fill previews, commands and cancellation. |
| 11 | Active-sheet table model | Current frame selects tables by its captured sheet; workbook-canvas-cell-source tests cover table painting and retained frames, and table resize/filter/total tests cover semantic targets. Old table-model bag identity is obsolete. |
| 12 | Window transaction freeze | Current window/frame tests derive freeze and layout from one captured version and hit frozen/scrolled cells. Old externally supplied transaction/read-context pass-through is obsolete. |
| 13 | Page pagination cache | workbook-grid-view covers print settings/manual breaks, retained page view across navigation, zoom geometry and mode changes. Exact old print-read counts/shared pages-array identity remain deferred. |
| 14 | Freeze/window derivation | Current window tests cover freeze, sheet dimensions and layout. Old fake frozenRows=99 on a four-row session with a caller-supplied five-row layout is not a supported workbook state or override API. Shared freeze geometry remains tested. |
| 15 | Defaults/sync forwarding | Current window-default test retains 50×24 chrome, 240×96 overscan and explicit options. Fake syncWindowState forwarding/revision=3 belongs to the deleted runtime. |
| 16 | Visible filter overlays | workbook-table-filter-overlay tests cover actual table/range header placement, scrolling and offscreen removal. Old broad empty aggregate overlay bags are obsolete. |
| 17 | Pivot grid pass-through | Current Pivot field/member/outline/filter overlay tests derive clipped targets from actual retained reports; no fake getGridOverlayReadModel identity/query-forwarding API remains. |
| 18 | Chart value/axis formatting | New workbook-chart-overlay test retains 1200 with source #,##0.00 and axis $0, verifying real 1,200.00 labels and $0 ticks. This replaces fabricated format-prefix strings. Current PivotChart integration covers executable field buttons. |
| 19 | Frozen/scrolled filter union | Current table/range filter overlay tests retain frozen headers, position scrolled headers and remove offscreen headers. |
| 20 | Active filter menu | WorkbookGrid DOM cases load actual menu options, apply/clear choices and restore focus; opaque menu getter forwarding is gone. |
| 21 | Table total commands | workbook-table-total session test executes Sum, verifies value 10 and exact undo; renderer total overlay tests retain pane placement. Callback factories are replaced by command descriptors. |
| 22 | Editor/formula assist | Current grid-frame test retains merged geometry, formatting, reference segments and captured drafts. WorkbookWorkspace.formula-editing DOM tests cover localized semicolons, autocomplete, signature options, picking and focus. Old arbitrary fake assist objects are not retained. |
| 23 | Filter menu commands | Actual Grid DOM filter flows cover opening/dismissal/apply/clear with focus and stale async ownership; old open/toggle/dispatch callback-bag identity is obsolete. |

Cell-source suite mapping:

1. Current workbook-canvas-cell-source retains Hello/red/left alignment through
   real workbook data (increment 640), with actual frame/clipboard coverage in
   workbook-grid-frame. Old read-context callback counts and fake one-cell batch
   shape are not product contracts; scan/cache counts remain deferred.
2. The same test verifies =1+2 displays as 3 normally and as formula text with
   Show Formulas. Existing captured-options/editing tests retain draft suppression.
   The old render-key string format is private and is not reproduced.
3. Default hyperlink color/underline is retained; explicit underline:false now
   works in canvas and print (increment 640). This reviewed correctness correction
   intentionally improves the old unconditional underline behavior.

Validation: 502 renderer cases before deletion; 476 renderer cases / 112 files
afterward; 1,721 session cases / 238 files; 102 focused grid/validation/formula-editing
DOM cases; renderer and app production builds; root checks (871/871 mappings).
No fresh browser run is claimed for removing this isolated cluster. The latest
print browser checkpoint is increment 640; broader final verification remains open.


## Renderer function façade — increment 642

Removed the 125-line createGridRenderController function bag. Its surface-resolver
caller now imports getSheetPointFromGridPoint directly; the resolver tests import
buildGridRenderTransaction directly. No shared rendering implementation is deleted.
The dedicated test moves to grid-rendering-primitives.test.ts with its existing
geometry/canvas/frame assertions preserved against the functions themselves.
Only four absent-property checks against the removed wrapper object are dropped.
All 476 renderer cases and 51 Grid DOM cases pass, as do renderer build and root
checks. Remaining interaction/input wrappers are not declared retired by this change.


## Interaction function façade — increment 643

Removed createGridInteractionController after replacing its surface intent and
resolver callers with direct imports. The three dedicated tests move intact to
grid-interaction-primitives.test.ts, preserving drag previews, pointer/header
intents, selection/cursors, active-table lookup and exact hit-test assertions.
No shared interaction algorithm is removed. All 476 renderer and 90 interaction
cases pass, with renderer build and root checks. Remaining interaction primitives
and their product reachability still require review.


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
