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
[the performance backlog](workbook-deferred-performance.md); preserve their budgets.
