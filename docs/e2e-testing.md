# Browser and release testing

`npm run test:e2e` builds all packages and the production app, then runs the
required browser suites. `npm run test:release` runs package tests, repository
checks, the same E2E gate, and the existing bundle budgets. `npm test` remains
the faster package/DOM layer; its success alone does not verify browser behavior.

The full gate requires macOS, Bun with `Bun.WebView` (CI pins public 1.4.2), Google Chrome,
Swift's compiler, and Poppler (`pdfinfo`, `pdftotext`, `pdftoppm`). It uses isolated
workbook storage and a disposable Chrome profile. The system clipboard checks
temporarily own the macOS pasteboard and restore its original flavors; do not run
two full gates concurrently or copy other content while those checks run.
The runner prevents idle display/system sleep for the duration of the gate.

## Required coverage

The runner discovers every `runtime-release*.test.ts` and `smoke-*.test.ts` file,
and also runs the editor, Pivot worker, native-export worker, calculation
scheduler, and system clipboard suites. Each file runs in its own Bun process
to bound native browser lifetime. A suite exceeding ten minutes is terminated,
with forced termination after a five-second shutdown grace. A failed suite, missing test summary, empty
suite, skipped required test, filtered tests or unfinished `test.todo`
fails the gate. A source check rejects `.only` in Bun suites and shared test
modules because Bun can silently omit other tests without reporting filtering.
Per-suite output and an execution
manifest are written to `.tmp/e2e/`; incomplete runs are marked incomplete.

| Workflow | Evidence |
| --- | --- |
| Editing, formulas, cancellation and navigation | Production UI, calculated values, trusted native keys, persisted documents |
| Undo/redo and autosave | Exact document restoration, reloads, failed-save retry and stale-operation checks |
| Formatting, tables, filters and validation | Production command scenarios, rejected edits, source smoke scenarios |
| Charts, pivots, slicers and timelines | Creation, manipulation, result consumers, workers, history and reload |
| Native/XLSX/CSV/TSV files | Round trips, diagnostics, rejected-open preservation, actual Chrome download to disk and file-input reopen |
| Workbook library and embedded images | Shared source/compiled scenarios; workbook isolation, deletion, decoded images, history and reload |
| Layout, scrolling, frozen panes and printing | Canvas pixel/geometry assertions, compact layouts, real Chrome PDF geometry/content |
| IME and touch | Chrome CDP composition in both editors with draft/commit history; 390px touch selection/editing and reload |
| External and rich clipboard | Native pasteboard integration against the compiled app, exact history and reload |

`native-browser.ts` uses browser input methods for authored interactions.
JavaScript evaluation observes UI/storage and instruments event trust; it does
not author changes through app internals or synthesized DOM input events.
Broader integration suites also use programmatic DOM controls and synthetic
inputs. They exercise application wiring and complement the narrower
trusted-input journeys; they do not prove native input for every workflow.
Chrome's CDP composition completion emits an untrusted `compositionend`; the
IME cases verify trusted start/update/input events and the end sequence, without
claiming that protocol simulation is hardware IME input.

## CI and focused runs

`.github/workflows/e2e.yml` runs package checks on Linux and the complete browser
gate on macOS for pushes and pull requests. Browser logs, screenshots and PDF
artifacts are uploaded even on failure. The job must pass before the workflow is
green; repository branch protection must separately require the job if merges
are to be blocked by it.

For faster development checks, use `npm run test:webview:release` for compiled
scenarios, `npm run test:webview:smoke` for source smoke tests, or
`npm run test:webview:clipboard` for both native clipboard scenarios. Run a
single file with `bun test tests/webview/<file>.test.ts` from `apps/msheet` after
building. A focused pass does not substitute for the full gate.

## Limits

The broad UI suite uses system WebKit and selected Chrome checks. Native keyboard,
IME, touch emulation and filesystem-download journeys specifically run in Chrome;
they do not prove hardware IME/touch behavior or Firefox compatibility. Screenshot
artifacts support review; automated visual checks currently target geometry,
canvas pixels and PDF content rather than a general screenshot-baseline system.

Large-workbook timing and retained-memory acceptance remain separate performance
work. `bulk-edit-performance`, `persistence-performance` and `pivot-performance`
are not silently included in the correctness gate or relabeled as passing. Run
their existing benchmark commands and consult
[the performance status](performance.md); preserve their budgets.

## Small-workbook workflow assessment

The CSV/TSV import controls, LET and HYPERLINK implementation phase closes at
`rust@0a139633`. The integration assessment on 2026-10-19 resolves all three
original small-workbook blockers together. CSV-imported formula-like literals
remain text; entered and XLSX-imported formulas calculate and navigate; LET-bound
links retain their destinations through target edits, copy/fill, history and
native/XLSX reopening. No production correctness fix was required by this pass.
See [known-gaps.md](known-gaps.md#practical-workflow-blockers) for the supported
contract and remaining workflow limits.

The earlier sales assessment at `9f2683d4` used 19 actual Chromium browser steps
and the full formula preset. Its sales-specific observations below are historical;
the phase-close pass exercises the combined import/formula workflows and existing
editing/file/persistence regressions described under Validation limits.

Retained inputs are in [fixtures/spreadsheet-readiness/](fixtures/spreadsheet-readiness/):

| Input | Purpose |
| --- | --- |
| [sales.xlsx](fixtures/spreadsheet-readiness/sales.xlsx) | Four orders, text IDs, dates, row formulas, cross-sheet tax rate, lookup, conditional sum and filtered subtotal |
| [types.xlsx](fixtures/spreadsheet-readiness/types.xlsx) | Explicit strings, leading zeroes, formula-like text, long identifiers, percentages, dates, multiline text and Unicode |
| [functions.xlsx](fixtures/spreadsheet-readiness/functions.xlsx) | Supported formula controls, LET compositions and HYPERLINK labels/navigation |
| [contacts.csv](fixtures/spreadsheet-readiness/contacts.csv) | Identifier, phone and label interpretation, quoted multiline text and Unicode |

No sheet exceeds thirteen populated rows or twelve populated columns. Fixtures were
authored independently using openpyxl 3.1.5; they have no dependency on an ignored
capture or generated app build. Optional regeneration, from the repository root
with Python and openpyxl installed:

```sh
python docs/fixtures/spreadsheet-readiness/generate.py
```

### Reproduce the sales workflow

Start the app with `npm --workspace @msheet/app run dev -- --host 127.0.0.1` and
use a disposable browser profile with IndexedDB available.

1. File > Open workbook: choose `sales.xlsx`. G2 displays `30`;
   J2 (`SUMIF`) displays `32.5`; K2 (`VLOOKUP`) displays `36`;
   L2 (`SUBTOTAL`) displays `82.5`.
2. Go to C2 using the name box and replace its quantity `2` with `4` in the
   formula bar. G2 must recalculate to `60`.
3. Select E2:G2 using the name box, Ctrl+C, go to E3 and Ctrl+V. E3 must contain
   `=C3*D3`; the copied row total remains `36`.
4. Select E2:G5 and press Ctrl+D. E5 must contain `=C5*D5`. Apply Bold through
   the toolbar and verify the range is bold.
5. Open the Region header filter menu and choose Ascending. IDs must be
   `00123`, `00789`, `00456`, `00100`, with formulas aligned to their rows.
6. Reopen that menu, turn off Auto Apply, deselect South and West, then Apply.
   Only North rows remain visible; L2 must display `57.5`.
7. Ctrl+Shift+S opens File > Save as…; choose the msheet format and Download
   `sales.msheet`. Open that downloaded file through File > Open…. Formulas,
   values, bold and the North filter must remain.
8. File > Save as…, choose the XLSX format and Download, then open the
   downloaded `sales.xlsx`. Verify the
   same values, formulas, formatting and filter. Import `contacts.csv` into a
   new sheet using File > Import CSV/TSV to exercise the import controls below.
9. Reload the browser and verify the active saved workbook and its sheets.
   File > Workbooks: open the saved sales workbook. Change C2 from `4` to `5`;
   G2 must become `75`. Ctrl+Z restores `60`; Ctrl+Shift+Z restores `75`.

The earlier sales browser run passed these controls. Native v5 save/reopen and browser reload
produced equal reconstructed canonical documents; the library reopened the
saved workbook with its filter, subtotal and added sheet. Autosave bytes were
read through the native adapter as an additional oracle. Authored changes used
browser input events and real controls, not injected session/runtime commands.
Downloads were actual filesystem downloads. File selection used Chrome's file
input support; native OS picker dialogs were not exercised.

Independent openpyxl inspection of the browser-downloaded XLSX confirmed both
original sheets, exact text IDs, G2 formula `=E2+F2` with cached value `60`, L2
formula `=SUBTOTAL(109,E2:E5)` with cached value `57.5`, E5 bold and `#,##0.00`
format, filter `A1:H5` with North criteria, and hidden Excel rows 4 and 5. This
is an independent file read, not an Excel/LibreOffice UI resave acceptance test.

### CSV/TSV import-control acceptance

File > Import CSV/TSV opens a raw preview before changing the workbook. Choose
Automatic or Text for each column, or **Import all columns as text**. Automatic
converts numeric, date and boolean fields; **Import formulas in Automatic
columns** is a separate unchecked option. Text always remains literal, including
when formula import is enabled. All rows are data; import does not remove a
header row. Empty fields remain blank cells.

1. Select `contacts.csv`. Verify that the raw preview still contains `00123`,
   `+441234567890`, `=1+1`, the quoted multiline note and Unicode. Cancel must
   leave both document and history unchanged.
2. Select the file again and set columns 1–3 to Text. Import. A2, B2 and C2 must
   be literal strings `00123`, `+441234567890` and `=1+1`; C3 must be literal
   `TRUE`. Confirm the stored literal value and source kind, not only the grid
   display. The session/runtime tests inspect these fields directly.
3. Undo removes the imported sheet in one step; redo restores it exactly.
   Save a native copy, create a new workbook, reopen the download and activate
   the contacts sheet. Its authored cells must remain unchanged.
4. Download CSV and reimport it with columns 1–3 selected as Text again. The
   exported field strings and reimported authored cells must remain exact.
5. Open `types.xlsx`, download CSV and import it with columns 1, 2, 5 and 6 as
   Text; leave columns 3 and 4 Automatic. Verify literal `00123`,
   `12345678901234567`, `=1+1`, `TRUE`, `2026-10-19`, `1E10`, multiline text
   and Unicode. The percent column must retain numeric `0.125`; the date column
   must retain a temporal source, rather than become text.
6. For an explicit formula control, import `=1+1,=1+1,12.5`, set column 2 to
   Text and enable formula import. Column 1 calculates `2`, column 2 stores
   literal `=1+1`, and column 3 is numeric `12.5`. With the checkbox off, both
   formula-like fields stay literal.

The preview shows at most ten rows, eight columns per page and 160 characters
per sample field. Paging retains every column choice; all-text applies to the
whole file. Samples never interpret or replace the retained raw strings. File
import/export preserves quoted LF, CRLF and CR within fields. Existing clipboard
newline normalization, manual formula entry and internal spreadsheet copy/paste
keep their prior semantics. Pending imports disable choices and cancellation;
Escape keeps focus inside the busy dialog. Session/file replacement discards
obsolete file reads and previews.

The source smoke and compiled native-input suites share
`workbook-delimited-import-behavior.ts`, using actual file inputs, keyboard
history and filesystem downloads. Focused owning-layer and DOM tests also cover
option ownership, invalid-option atomicity, locale-sensitive Automatic parsing,
preview bounds, cancellation, file replacement, pagination and busy focus.

### Formula compatibility control

Open `functions.xlsx`. B5 is `=LET(x,2,x*3)` and returns `6`.
B7:B8 exercise sequential and nested bindings (`10`, `5`); B9:C9 spill the
array result (`2`, `4`). Controls B2:B4 return `6`, `40` and `20` for SUM,
SUMIFS and XLOOKUP. B6 displays `Invoice` and links to `https://example.com`.
B10:B13 cover omitted/numeric labels, IF/LET composition and an internal link.

`workbook-let-behavior.ts` is shared by the source smoke and production
Bun.WebView tests. It enters LET through native formula-bar input, edits a
precedent and observes the dependent, copies/fills relative references,
undoes/redoes, and downloads/reopens native and XLSX files through file inputs.
Owning-layer tests cover calculation, lexical dependencies, reference highlighting,
name rewriting, resource limits, history, native bytes and XLSX formula XML.

`workbook-formula-hyperlink-behavior.ts` runs in source and production Chromium.
It uses controlled local HTTP destinations and actual modified clicks, checks
no requests occur during calculation, changes targets with identical labels,
checks dependent values, copy/fill and history, then reopens native/XLSX files
from empty workbooks and reloads the browser. The reopened XLSX is also changed
to ordinary text to detect stale authored destination metadata.

### Combined-feature integration control

`runtime-release-csv-formula-integration.test.ts` uses the production build and
actual Chromium input. It imports CSV with literal HYPERLINK and LET expressions
in Text columns, enters real formulas alongside them, follows controlled local
HTTP destinations, and checks dependent values. It edits a target without changing
the label, copies/fills LET-bound hyperlinks, copies and re-enters literal text,
undoes/redoes, downloads/reopens native and XLSX files, and reloads the browser.
The reconstructed saved document is exact across reload. Neither calculation nor
clicking the imported literal opens a destination. After XLSX reopening, both the
plain HYPERLINK and LET-bound formula still calculate and navigate, and a further
target edit updates both destinations.

The session integration tests additionally enable formula import explicitly:
Text columns remain inert while Automatic columns evaluate HYPERLINK. The app's
adapter integration test checks literal/formula separation and literal editor
re-entry through both native and XLSX bytes. These augment owning-layer tests;
the browser is not the only semantic oracle.

### Validation limits

The phase-close pass ran all 36 workspaces' normal test suites and typechecks,
covering the phase's transitive dependents. Two runtime API enumeration assertions
were stale after LET added `isFormulaFunction`; correcting those expectations made
the complete normal runtime rerun pass. Repository checks, changed-test lint,
corpus-base checks and the phase-wide untested-source selection check passed.
The latter retains the existing justified allowance for declarative
`field-ownership.ts`; Stryker remains owner-disabled.

Seventeen production-browser cases passed: the combined integration control;
existing CSV/native keyboard, IME, touch and download/reopen checks; LET and
HYPERLINK workflows (including 900px and 1280px navigation); and the existing
file/persistence group. The last group uses Bun WebView's WebKit backend and
covers 150-edit autosave/reload, portable native files, manual safe links, scoped
names, XLSX semantics/hidden rows and deleted-library handling. The other groups
use Chromium. CDP file inputs and real filesystem downloads were exercised;
native OS picker dialogs were not. The shared CSV test driver uses select
type-ahead because CDP arrow events did not operate native select popup menus
on this Mac.

The production analyze build and bundle check passed at **3,759,992 raw JavaScript
bytes**, unchanged from `0a139633`, below the existing **3,761,000-byte** ceiling.
All other bundle and performance thresholds remain unchanged. This pass does not
establish a performance claim.

The complete `test:release` / `test:milestone` aggregates and full browser matrix
were **not** run. In particular, runtime/native `test:large` capacity suites,
the full 200-seed differential harness, system clipboard with external apps,
external Excel/LibreOffice resave acceptance, and performance experiments remain
outside this pass. Normal suites include their bounded harness/corpus coverage.
`verify:change` / `test:changed` were not claimed as passing aggregates because
they also launch capacity steps; their applicable checks were run separately.
The separate WebKit selection-observation failure remains open in
[performance.md](performance.md).

That assessment observed reload starting on the first visible sheet. The later
working-position slice closes that local-library gap; its production probe is
`apps/msheet/tests/webview/smoke-working-position.test.ts`. It authors Sheet2 near
M80, switches to another workbook and back, reloads, checks both sheet memories,
renames/hides/deletes sheets, changes column width, narrows the window, discards an
unfinished draft and continues editing. It compares stored native bytes and
library metadata across navigation. Owning session/renderer tests cover corrupt
state, smaller grid dimensions, frozen/hidden axes, split panes and navigation
while geometry is unavailable; app tests cover coalescing, lifecycle identity
races, storage failures and no content save. Local view state is excluded from
native/XLSX downloads; see [the contract](known-gaps.md#local-working-position).

## Cell-note UI

`apps/msheet/tests/webview/smoke-cell-notes.test.ts` runs against the production
entry with native browser input. Its imported fixture was created by local Excel
16.114 and includes multiline literal HTML-looking text and a note on an empty
cell. The workflow reads notes by pointer/keyboard, authors formula/blank/empty
notes, edits/cancels/deletes, exercises undo/redo, narrows the desktop viewport,
reopens native/XLSX downloads and continues editing. Downloads and screenshots
stay under `.tmp/cell-note/browser`; check the fresh XLSX in Excel as a separate
external-consumer step. Local Excel 16.114 confirmed multiline text, original
authors, a blank-cell note and an empty note in the production export, while the
formula cell still calculated 5. `MSHEET_NOTE_INPUT` can select a scratch input with the
same fixture cells. This is not threaded-comment or performance acceptance.

The error-state visual is a separate isolated rendering of actual component
markup from a stale-revision DOM test with the production stylesheet. It is not
a production-browser reproduction of a concurrent workbook change.

## Passwordless protection

`apps/msheet/tests/webview/smoke-passwordless-protection.test.ts` uses the normal
production entry with native browser input. It authors Input/Total cells, unlocks
A2, protects B2's formula, and checks grid typing, formula-bar rejection, native
clipboard spanning-paste rejection, fill and clear rejection, readable notes and
configured note/format permissions. Cancellation, mixed locking, checked and
unchecked radio-group reverse Tab, normal/narrow layouts, undo/redo, native/XLSX
reopening and continued editing are covered. The native paste uses the app's
finder/menu paste bridge with standard browser clipboard permission; a clipboard
snapshot is restored only while the test still owns its change count. No
spreadsheet/session test hook is used. Synthetic imported verifier/range metadata
exercises status/preservation, not password verification. French startup uses the
browser's preferred-language override.

Run after `npm run build --workspace @msheet/app`:

```sh
bun test apps/msheet/tests/webview/smoke-passwordless-protection.test.ts
```

Downloads and screenshots stay under `.tmp/protection/browser`. Stale-rejection
and read-limit fallback screenshots are explicitly isolated real component DOM
renders with production CSS, rather than production concurrency/limit probes.
Fresh-export Excel acceptance is separate: open the production download, type
into unlocked A2, confirm B2 recalculates, attempt a locked B2 edit through the
keyboard and verify Excel's protected-sheet alert, then deliberately unprotect
and revise the formula. Excel's AppleScript/object-model writes can bypass this
UI restriction, so their apparent success is not a protected-edit oracle.

Local Excel 16.114 (2026-10-20) accepted the fresh production export directly:
A2 was unlocked and B2 locked; native keyboard input changed A2 from 12 to 15,
recalculating `=A2*3` from 36 to 45. Native typing into B2 produced the protected
sheet alert and retained the formula. Deliberate Unprotect Sheet then allowed
`=A2*4`, producing 60. The probe workbook was closed without saving, leaving the
fresh download unchanged and restoring the original open-workbook inventory.
This verifies passwordless template editing, not password creation/verification
or a complete external edited-resave compatibility route.


### Protected AutoFilter

`smoke-protected-autofilter.test.ts` uses the normal production entry and native
browser input. Author a range filter, unlock its body, protect with AutoFilter
only, select A, and check SUBTOTAL changes 60 → 10. Undo/redo restores visibility
and summary; clearing criteria restores 60. Reprotect with Sort only: criteria,
condition and color-filter controls are disabled, while body sorting works and
opening/changing menu modes commits nothing. Save native/XLSX copies, reopen each,
sort again, deliberately unprotect, edit and reprotect, then apply criteria again.
Import the retained Excel empty table with locked headers/totals, apply its first
criterion and clear it, check subtotal 10/60, and sort the body at narrow width.
Screenshots/downloads stay under `.tmp/autofilter/browser`.

Local Excel 16.114 probes (2026-10-20) used native filter/sort controls on a scratch
workbook. With AutoFilter allowed and Sort denied, locked cells could be filtered
and criteria cleared; ribbon sorting and filter removal were disabled. With Sort
allowed and AutoFilter denied, criteria controls were unavailable; selecting the
unlocked body explicitly allowed a range sort with a locked header. Quicksort from
the locked header rejected. A locked blank outside the key column on a filtered-out
row blocked sorting without moving data. A real table's first criterion worked
with locked headers/totals, changing SUBTOTAL 60 → 10; clearing restored 60.
Unlocking its header permitted native quicksort while locked totals remained.
Removing its AutoFilter before protection left filter creation unavailable despite
AutoFilter permission. Native UI is the enforcement oracle; object-model writes
can bypass protected editing. The retained `excel-protected-empty-table.json`
fixture contains the actual Excel XLSX (empty `<autoFilter>`, totals and protection)
and exercises first criteria and another adapter exchange. These are bounded
controls, not a claim of complete protected-sheet parity with Excel.
