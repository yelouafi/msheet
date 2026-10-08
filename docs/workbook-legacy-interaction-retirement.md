# Legacy interaction retirement

The public interaction entry exposes the current workbook controller. Shared
host input types live in `packages/interaction/src/input-types.ts`. Increment 621
completes review of the legacy controller scenarios and deletes
`packages/interaction/src/InteractionController.ts` and its dedicated test suite.
Current interaction and app tests own the retained coverage. The entries below
record migrations, corrected product gaps, and the explicit Pivot painter policy
difference. Broader legacy session/renderer retirement remains separate work.

## Migrated end-to-end flows (increment 614)

All seven declarations in `packages/interaction/src/__tests__/flows.test.ts`
now use the current public interaction controller and session runtime entry.
Throwing module mocks reject the legacy workbook and root session entry.
Original scenario titles, inputs and expected formulas/results are retained.

| Scenario | Retained behavioral evidence |
| --- | --- |
| Formula typing and clicks | Inputs 10/20; draft `=A1+B1`; committed value 30; active cell moves from C1 to C2. |
| Pivot value click | Region/Sales, North=10/South=20, anchor A9; selects the North value by layout metadata; exact `=GETPIVOTDATA("Sum of Sales",$A$9,"Region","North")`; value 10 in F5. Editor routing and active/released reference pointer remain asserted. |
| Named cell click | A1=10 named Revenue; exact `=Revenue`; value 10 in B1. |
| Arrow range insertion | Values 5/10/15; reverse draft `=SUM(A3:A2`; completed sum 25 in A4; selection moves to A5. |
| Arrow named range | A2:A3=10/15 named Sales; first draft `=SUM(A3`, extended draft `=SUM(Sales`; result 25. |
| Cross-sheet editing | Sheet1 A1=50; editing remains owned by Sheet2 while pointing on Sheet1; exact `=Sheet1!A1+1`; formula-bar commit produces 51 on Sheet2. |
| Clipboard navigation/history | Copy A1:B1 containing A/B; two down and two right keys; paste into C3:D3; undo removes both and redo restores both. Added exact before/after document comparisons. |

Async handlers replace the old boolean admission result: each tested key must
return a non-null handled promise, which is awaited before checking semantic
state. Pointer IDs replace the old generic formulaRef/idle mode assertion.
Pivot source fields are explicitly named region/sales instead of legacy-generated
IDs. The same layout role/member selects the target; no coordinate/value check is
removed. Current snapshots expose stored numeric values, so the old engine's
formula materialization helper is no longer needed. Every fixture now disposes
both controller and session after its case.

Validation: all 92 interaction tests / 9 files, interaction TypeScript build and
repository checks (871/871 reviewed workbook mappings) pass. Logs are
`.tmp/flows614-test.log`, `.tmp/flows614-build.log` and `.tmp/flows614-check.log`.
This is a flow-suite migration, not evidence that the remaining legacy controller
suite is redundant or that all session/renderer compatibility code can be deleted.


## Migrated editor routing (increment 615)

Eight declarations move from InteractionController.test.ts to the guarded
workbook-editor-routing.test.ts. Titles and behavioral assertions are retained:
right-arrow navigation to B1 in grid mode; typing x at A1 in editor mode;
committing 42 from the cell editor moves to A2 while formula-bar Enter stays at
A1; invalid Maybe against the Yes list remains active through Enter, Tab and a
B2 pointer click with Choose Yes. feedback; Alt+Enter in the cell editor and
Ctrl+Enter in the formula bar produce 42 plus a newline with caret 3; Escape
cancels the draft and restores grid routing. Idle pointer state maps to both
current pointer IDs being null. New checks verify committed numeric values and
unchanged workbook/history on rejection, soft line breaks and cancellation.

The first draft of the port used raw session.beginEdit and failed three routing
assertions. Current interaction intentionally receives editor entry through its
beginEdit intent (or explicit host focus facts), while the old session implicitly
synchronized routing. The fixture now uses controller.dispatch(beginEdit), as
existing current-controller tests do. No expected routing, validation text or
product logic was changed to make the migration pass. Accepted key intents return
non-null awaited promises rather than the old boolean result.

The eight legacy declarations are removed only after their current counterparts
pass. The final interaction suite has 92 tests / 10 files; build and repository
checks pass. Nineteen declarations remain in the legacy controller suite. That
remaining coverage must be reviewed before deleting the internal implementation.


## Migrated pointer routing (increment 616)

Seven declarations move from InteractionController.test.ts to the guarded
workbook-pointer-routing.test.ts with their original titles and expectations:

- B2 pointer down selects B2; dragging to D4 extends its range.
- A1-to-A1 intermediate movement retains drag ownership before B1 and B2 moves.
- Shift-click D4 extends the B2 anchor to D4.
- Additive C3-to-D4 dragging preserves the separate A1 range and C3 active cell.
- Formula reference picking creates =A1, releases the pointer while retaining
  editor routing, and subsequent insertion produces =A1+ with caret 4.
- Dragging B2:B3 while editing =SUM( produces =SUM(B2:B3 and keeps editor routing.
- Clicking B1 inside merged A1:B1 inserts the A1 anchor while editing C1.

Current owned pointer IDs replace the old generic pointer mode; release checks
assert both IDs are null. Selection/reference cases additionally check unchanged
workbook/history. All migrated expectations pass without corrections. The old
copies are removed only after the combined 99-test suite passes; the final suite
has 92 tests / 11 files. Interaction build and repository checks also pass.

Twelve legacy declarations remain: AutoSum preview, formatting shortcuts,
source-edge fill, clipboard overlay policy, rejected Delete, two checkbox cases,
two PivotTable filter cases, two format-painter cases, and hyperlink activation.
The internal implementation remains until these contracts have been reviewed.


## Migrated keyboard commands and corrected outline behavior (increment 617)

Three more declarations move to guarded workbook-command-routing.test.ts:

- Ctrl+D copies Down through A1:A3; Ctrl+R copies Right through A5:C5.
  Two commands add exactly two history entries, relative to current-runtime seed
  commands. Both keys on A9 remain no-ops with identical workbook/history.
- Copying keeps the outline through ArrowRight, then typing x hides it and enters
  editor routing while retaining the capture.
- Delete against nonblank North list validation is handled but rejected. North,
  workbook and history remain unchanged; error coordinates remain A1 and the copy
  outline hides while its captured data remains available.

The initial port incorrectly checked a null clipboard rather than its visibility.
Correcting that assertion exposed two real failures. Session editor entry and
selection clearing now dismiss the outline without dropping the capture; clearing
protects a newer clipboard epoch published by a listener. Session coverage tests
editor entry and fresh-copy retention. A separate fixture correction maps error
coordinates to the current flat issue fields. All 95 old-plus-new interaction
cases pass before removing the three exact declarations. Final checks pass 92
interaction cases, 1,720 session cases, both builds and repository checks.

Nine legacy cases remain: AutoSum, formatting shortcuts, two checkbox cases, two
PivotTable menu cases, two format-painter cases, and hyperlink activation. Current
app command routing handles some outside WorkbookInteractionController; map those
entry points before deciding whether product behavior or only test coverage is
missing. Performance work remains deferred.


## Migrated product command entry points (increment 618)

Four exact legacy declarations now exercise WorkbookWorkspace with current
runtime sessions and throwing legacy workbook/store guards. AutoSum uses the
original Alt+Equal (key ≠) gesture with A1=10/A2=20 and active A3, verifies the
uncommitted =SUM(A1:A2) draft, unchanged selection/workbook/history and editor
routing, changes the formula bar to =COUNT(A1:A2), then commits and verifies value
2 and grid routing. Ctrl+U retains its original text cell and underline result.
The two checkbox cases preserve Space-then-click toggling, distinct history,
undo back to an absent cell, and selecting inactive A2 before toggling it.
Checkbox input now targets the actual rendered checkbox element, whose session
command owns selection and mutation, rather than the retired generic cell handler.

AutoSum and both checkbox ports pass immediately. Ctrl+U exposes a missing current
handler: the advertised Ctrl+B/I/U shortcuts are not dispatched. Current
WorkbookInteractionController now maps Ctrl/Meta B/I/U to the existing session
text-style toggle command. Three parameterized interaction cases verify toggling,
uppercase Command-key input, undo, modified-key exclusions, non-grid focus and
active editor exclusion. The UI test verifies default prevention and underline.
A test-only TypeScript error in the added numeric assertion is corrected by
passing null for absent values to the existing unwrap helper.

Both focused app suites pass 36 cases before the four original declarations and
now-empty keyboard describe block are deleted. Final interaction validation passes
91 cases / 12 files. Five legacy declarations remain: two PivotTable filter-menu
cases, two format-painter cases and hyperlink modifier activation. Import inventory
is regenerated. Logs: .tmp/commands618-dom-new.log (confirmed shortcut gap),
.tmp/commands618-dom-final.log and .tmp/commands618-interaction-final.log.


## Migrated format painter (increment 619)

The two painter declarations move to workbook-painter-routing.test.ts, guarded
against legacy workbook/root-session imports. The successful drag retains the
original Source A/B, bold/yellow styling, Keep A/B destination values, D4:G5 tile
checks and Escape cancellation. Current startFormatPainting captures synchronously;
finishCellPointer awaits the command. Null painter state replaces the old active
boolean and idle pointer IDs replace generic pointerMode. Added checks prove one
history entry and harmless repeated release.

The rejected-destination fixture deliberately differs from the original. The old
engine rejected painting any generated PivotTable cell; the current runtime allows
formatting without replacing generated data. The first literal port therefore
committed instead of rejecting. Current formatting support is also exercised in
packages/workbook-runtime/src/__tests__/pivot-grouped-layout-persistence-legacy-parity.test.ts.
The revised port keeps the East20/West30 report with a Region report filter and a
source two rows/columns beyond its result. It proves that allowed painting leaves
all Pivot results and definitions intact, disarms, and undoes to the exact prior
document. It then protects that same sheet and verifies rejected painting at the
same report start leaves workbook/history and captured painter unchanged until
Escape. This preserves the rejection-retention contract without reintroducing the
retired blanket restriction. No production changes accompany this review.

All 93 old-plus-new interaction cases pass before deleting the two legacy copies;
final 91 cases / 13 files, build and root checks pass. Three legacy declarations
remain: PivotTable menu open/close/invalid target, menu dismissal on leaving a
report, and ordinary versus modifier hyperlink clicking.


## Migrated report-filter menus (increment 620)

Both PivotTable menu declarations move to WorkbookWorkspace.pivot.dom.test.tsx.
The current host owns transient menu state, so clicking the real Region trigger
and querying its dialog/aria-expanded replaces old session active-target access.
The missing-filter case calls getWorkbookPivotReportFilterMenu and expects null.
Original Region/East20/West30 data and J11 departure coordinates are preserved;
open/close also proves unchanged workbook/history, and within-report selection
preserves the popup. Tests continue to guard against legacy workbook/store loads.

After correcting fieldName and awaiting the selection act fixture, the departure
case fails alone: the popup survives selection outside its report. The overlay
now retains opening selection identity and consults the existing session active
Pivot read model after selection changes. It keeps the popup only for its owner.
All 31 Pivot UI cases pass. Both legacy copies and createPivotFilterTarget are
removed; the old suite retains only hyperlink modifier activation. Relevant
production and test build/check evidence is recorded in the cutover audit.


## Hyperlink modifier activation and controller removal (increment 621)

The final declaration moves to WorkbookWorkspace.selection.dom.test.tsx, retaining
C3=Docs and https://example.com/docs. Ordinary click selects C3 without opening;
Ctrl-click opens exactly once through the browser host with noopener/noreferrer,
leaves no selection pointer, and preserves workbook/history. The first test fails:
current pointer handling had no hyperlink activation path.

Session hyperlink resolution now accepts an optional explicit source cell,
validates its visible sheet and bounds, and resolves merged anchors without
changing selection. Interaction handles the normalized modifier gesture, excludes
ordinary/extended selection, editing and painter modes, cancels pointers, and owns
internal navigation. The app opens only a successful external destination
synchronously within the pointer event. Unsafe protocols are consumed without
opening a URL. Headless cases cover internal navigation, unsafe URLs, gesture
exclusions, merged source cells, absent links and invalid targets. An initial
parameter-name collision with the resolver's local target variable is corrected
before the retained test runs; no behavior expectation is relaxed.

Once current coverage passes, the last legacy suite and 510-line implementation
are deleted. Public-entry tests guard the legacy workbook/root-session entry and
continue asserting the retired class is absent. Source searches find no callers;
the remaining exact class-name occurrence is the negative export assertion.
Final validation: 90 interaction tests / 13 files, 1,721 session tests / 238 files,
13 selection UI tests, session/interaction builds, app production build and root
checks. See increment 621 of the cutover audit for logs. No fresh compiled-browser
or full-workspace acceptance is claimed by this retirement step.
