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

Assessed `rust@9f2683d4` on 2026-10-19 with 19 actual Chromium browser steps and
the full formula preset. Scope was rapid practical feedback: no large workbooks,
capacity suites, production build, or compiler/storage/scheduler experiments.
The ranked blockers live in [known-gaps.md](known-gaps.md#practical-workflow-blockers).

Retained inputs are in [fixtures/spreadsheet-readiness/](fixtures/spreadsheet-readiness/):

| Input | Purpose |
| --- | --- |
| [sales.xlsx](fixtures/spreadsheet-readiness/sales.xlsx) | Four orders, text IDs, dates, row formulas, cross-sheet tax rate, lookup, conditional sum and filtered subtotal |
| [types.xlsx](fixtures/spreadsheet-readiness/types.xlsx) | Explicit strings, leading zeroes, formula-like text, long identifiers, percentages, dates, multiline text and Unicode |
| [functions.xlsx](fixtures/spreadsheet-readiness/functions.xlsx) | Supported formula controls and unsupported LET/HYPERLINK examples |
| [contacts.csv](fixtures/spreadsheet-readiness/contacts.csv) | Identifier, phone and label interpretation, quoted multiline text and Unicode |

No sheet exceeds six populated rows or twelve populated columns. Fixtures were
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
7. Ctrl+Shift+S downloads `sales.msheet`. Open that downloaded file through
   File > Open workbook. Formulas, values, bold and the North filter must remain.
8. File > Download > XLSX, then open the downloaded `sales.xlsx`. Verify the
   same values, formulas, formatting and filter. Import `contacts.csv` into a
   new sheet using File > Import CSV/TSV to exercise the blocker below.
9. Reload the browser and verify the active saved workbook and its sheets.
   File > Workbooks: open the saved sales workbook. Change C2 from `4` to `5`;
   G2 must become `75`. Ctrl+Z restores `60`; Ctrl+Shift+Z restores `75`.

The browser run passed these controls. Native v5 save/reopen and browser reload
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

### Reproduce the blockers

**CSV:** File > Import CSV/TSV, select `contacts.csv`, and inspect A2:C3. IDs
lose leading zeroes; phone numbers lose their leading `+` or `0`; literal
`=1+1` displays `2`; `TRUE` becomes a boolean. File > Download > CSV emits
`123,441234567890,2` for the first record's first three fields. Multiline text,
comma escaping and Unicode survive. Quoting CSV fields does not encode types.

For the app's own exchange path, open `types.xlsx`: A2 is text `00123` and B2
is literal text `=1+1`. Download CSV and reimport `Types.csv`. A2 becomes
numeric `123`, and B2 becomes a formula. XLSX imports the original authored
types correctly; the blocker is CSV re-interpretation without type controls.

**Formulas:** Open `functions.xlsx`. B5 is `=LET(x,2,x*3)` and B6 is
`=HYPERLINK("https://example.com","Invoice")`; both display `#NAME?` with
unknown-function errors. Controls B2:B4 return `6`, `40` and `20` for SUM,
SUMIFS and XLOOKUP. This is missing calculation functionality, not an XLSX
formula parsing or serialization failure.

### Validation limits

Bun WebView was unavailable, so this bounded experiment used installed headless
Chromium through CDP against Vite source. Screenshots verified the grid results.
The existing headless text-paste, autofill, filter/sort and formatting suites
also passed: 31 tests in four files. Existing regression tests were unchanged;
the full release gate was not run.

Single-run scripted step observations were: Sales open 421 ms; quantity edit
714 ms; copy/fill/bold 84–198 ms; sort/filter 127–180 ms; native save/reopen
59/225 ms; XLSX export/reopen 229/186 ms; browser reload 1,243 ms; library open
399 ms. These include automation, polling, native-adapter readback and settling
time in an already-running development browser. They establish neither a
production performance budget nor a cold-start regression. No disruptive pause
was observed in this small workload. The separate WebKit selection-observation
failure remains open in [performance.md](performance.md).
