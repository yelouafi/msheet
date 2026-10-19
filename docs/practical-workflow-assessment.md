# Practical spreadsheet workflow assessment

Assessed on 2026-10-19, branch `rust`, production revision
`e8279768924e085d1a85e5e83f290d2f6c328460`.

## Current status

The findings and action counts below describe that baseline. F1 is resolved by
the subsequent bounded insertion fix `3d1b2ff2` on `rust`: overflowing row/column and table
insertions reject atomically instead of discarding authored cells. Headless
regressions cover batch rollback, derived results, history and native bytes; the
production browser regression checks visible rejection and unchanged saved data
after reload. The fixed grid size and separate metadata projection policies remain.

F3 is resolved by `5adc8951`: CSV scrolling stays inside a labeled, keyboard-focusable preview,
with All Text, pagination, formula choices, Cancel and Import outside it. Native
pointer/keyboard tests pass at 1440×900 and 900×900, covering both scroll axes,
choices across pages, all 610 raw fields, cancellation, focus, exact undo/redo
and reload. The insertion-safety control also passes. Focused DOM tests retain
interpretation and pending-import behavior. Historical F3 and its workaround
below describe the assessed baseline.

F2 explanations and recovery instructions are improved at the existing runtime
guards. Filter-region rejection now says to remove the worksheet filter region
and cut again; formula-reference rejection suggests moving the complete referenced
range where possible. Other restrictions may still apply, and unsupported partial
moves remain unsupported. Native diagnosis on `3840a852` already showed specific
semantic errors: the historical generic retry message was not reproduced. Headless
and DOM regressions cover the two explanations and atomic rejection. Production
browser checks on the original contacts and Orders reproductions pass, including
both rejection paths, unchanged saved bytes and usable redo, the supported full-block
move with exact undo/redo and reload, and the insertion-safety control. Preview checks
also pass at both 1440px and 900px widths; build budgets are unchanged.
Historical F2/F3 findings and counts below remain unchanged.

## Historical conclusion at the assessed baseline

**The app can complete a broad set of ordinary spreadsheet tasks, but this
revision is not a dependable general replacement while insertion can silently
discard records from a modest imported workbook.** The problem appeared with
120 sales, not a capacity test. Undo recovers the record during the session;
redo and reload preserve its loss.

Budget summaries, reconciliation, invoice calculations with LET and cross-sheet
tax, catalogue lookups, controlled text imports, task tracking, overnight
timesheets, cleanup, filtered analysis, manually refreshed pivots, charts and
dynamic reports all have successful production journeys retained below.
Native and XLSX reopening continued to calculate after edits. This is evidence
for those workflows, not a claim of complete Excel compatibility.

Several operations require deliberate workarounds: provide spare grid rows
before structural insertion, clear a worksheet filter and move the complete
referenced calculation block when partial moves are refused, use keyboard
access for the overflowing CSV all-text control, and reactivate the desired
sheet after browser reload. Ordinary partial moves inside a filter or partially
intersecting an aggregate reference cannot be completed directly.

## Method and bounds

The application was built once with `npm run build`. All assessment journeys
use `startCompiledWorkbookServer`, serving only the normal production entry and
assets. No production behavior was changed. Additions are assessment scripts,
independent fixtures and documentation (T0).

Primary fixtures contain 60–120 data rows, 5–15 columns and two to five sheets.
The largest has 2,212 populated cells and 548 formulas; `operations.xlsx` has
582 formulas. The padded sales variant has 161 physical rows, with a single
spare-row marker outside the source dataset. All are far below 20,000 populated
cells and 5,000 formulas. Small fixtures isolate failures and native clipboard
transport; they do not replace the main journeys.

Inputs and independent totals are in [fixtures/practical-workflows](fixtures/practical-workflows/README.md).
For example, Python independently calculates budget total `1922.02`, January
Food `150.10`, invoice total `3850.53`, bank `1780.80`, ledger `1783.30`,
timesheet hours `451`, sales revenue `4355.20` and North revenue `1110`.

Authored operations use actual file inputs, the name box, formula bar, native
keys and pointer controls. Native HTML select changes and external TSV pastes
also use DOM control/clipboard events through the production UI handlers.
They are UI wiring checks; native event trust is not claimed for those subsets.
No browser operation writes session/runtime objects or IndexedDB directly.
Saved documents are read for exact types, formula text, values, filter state,
formats, hyperlink destinations and history equality. Independent openpyxl,
CSV and gzip/JSON readers inspect actual filesystem downloads. Canvas pixels
check the project's green conditional-format result; chart DOM values check
live source/label changes. These checks complement, rather than replace,
focused headless tests at the owning layers.

## Coverage matrix

The reusable runner is
[`practical-workflows-assessment.test.ts`](../apps/msheet/tests/webview/practical-workflows-assessment.test.ts).
Each numbered family retains its task ledger, assertions, saved document and
screenshot under `.tmp/practical-workflows/<family>.*`. Those are generated
evidence, not required source inputs. The runner and retained fixtures reproduce
them after cleanup. The matrix counts task-level changes/imports/navigation;
polling, screenshots, assertions, input-focus clicks, preview paging and merely
opening the library menu do not count. Repeated diagnostic attempts are excluded.

| Workflow | Fixture and meaningful actions | Outcome and exact controls | Reproduction/evidence family |
| --- | --- | --- | --- |
| Monthly budget | `operations.xlsx`, Budget; 10 | Pass: amounts and categories changed, transaction added, formulas cleared/filled, undo/redo, reopen and edit. Total `1922.02 → 1996.15`; remaining `205.90` and share `0.2570732874787984` checked. | `01-budget` |
| Expenses/reconciliation | `people.xlsx`, Bank/Ledger; 9 | Pass: two 60-row lists, duplicates, missing ID, refunds, discrepancy filtering, corrected charge and ID, history/reopen. Difference `2.50 → 0 → -2`; duplicate discrepancy `73.26`. | `02-reconciliation` |
| Orders/invoices | `operations.xlsx`, Orders/Rates; 17 | Pass: quantity, price-based LET net, discount and tax dependencies; same-label link target change, copy, native save/reload, sort/filter with IDs, formulas, bold and link destinations kept together. First revised invoice `42.6275`; sorted invoice `132.16`; total `3818.952`. | `03-orders` |
| Inventory/lookups | `operations.xlsx`, Catalogue/Movements; 8 | Pass with spare rows: missing product becomes resolvable after catalogue append; price/quantity/stock updates, catalogue insertion and undo, reopen/edit. Order value `4.25 → 17 → 23`; new product `57.50 → 23`. | `04-inventory` |
| Contacts/identifiers | 60-row CSV/TSV; 10 | Pass with layout workaround: Text/Automatic choices, preview/cancel, all-text import, history/reopen/edit. Exact zero-prefix IDs, 17-digit ID, phone prefix, Unicode, quoted LF and formula-like HYPERLINK remain literal. Numeric/boolean Automatic controls and text dates checked. | `05-contacts`, `contacts-preview.png` |
| Project tracking | `people.xlsx`, Projects; 11 | Pass: imported status dropdown, progress/owner updates, green conditional-format pixels, status sort, Done filter, full row association, history/reopen and owner-list validation. Done count `20 → 21`; average progress `31/60`. | `06-projects`, `projects-conditional-format.png` |
| Timesheets/dates | `people.xlsx`, Timesheets; 9 | Pass: overnight `22:00–06:00 = 8h`, then `9h`; rate change, month boundary, currency format/history, reload and edit to `06:30`, pay `276.25`. Ambiguous imports handled explicitly as Text in contacts; no automatic interpretation is asserted as universally correct. | `07-timesheets`, `05-contacts` |
| Data cleanup | `people.xlsx`, Cleanup; 11 | Pass: TRIM/PROPER/LOWER/VALUE, UI whitespace transform and undo/redo, domain replacement and undo, literal numeric text, explicit date-like text, duplicate removal by ID and undo, reopen. | `08-cleanup` |
| Filtered analysis/pivots | 120 sales, padded variant; 15 | Pass with explicitly padded input after F1: Region/Paid filters, subtotal `1110`, multi-column Region/Qty sort, regional pivot, manual retained result, refresh after edit `4355.2 → 4369.6`, source insertion/addition and refresh `4406.6`, reopen. | `09-analysis`; original failure `18-boundary-loss` |
| Charts/presentation | `analysis.xlsx`, Report; 14 | Pass: chart creation; category, source value, title and source-range changes; live bar `1234.5`; currency/alignment/wrap, actual pointer column resize, unfreeze/refreeze, reload with numeric value intact. | `10-charts` |
| Dynamic formula reports | `analysis.xlsx`, Report/Sales; 13 | Pass: SORT/UNIQUE/FILTER, LET average, aggregates, empty match, spill obstruction/removal, IF branch changes, inactive-source edit, full history/reopen, subsequent live source edit. Revenue branch `4358.7`, dependent `8717.4`, then `4372.7` after reopened-source edit. | `11-dynamic-reports` |
| Structural editing | `operations.xlsx`, plus original unpadded sales; 22 | Qualified: 16 actions for row/column insertion/deletion, relative fill and absolute tax reference, multi-step undo/redo, full-block move/undo, referenced-sheet rename and continued editing after reload. Six additional actions reproduce/recover F1. F2 requires the full-block workaround. | `12-structure`, `18-boundary-loss`; two explicit headless regressions |
| Workbook lifecycle/exchange | Operations; actual Google Sheets corpus export; 20 | Pass: import/edit, actual native/XLSX/CSV downloads and reopen, new workbook, library switch/reopen, browser reload and further edits. Native `40.8`, XLSX `51 → 61.2`, library-original `71.4`. Sheets-origin data and new COUNTIF survive exported XLSX reopening; subsequent gender edit updates count `15 → 14`. | `13-lifecycle`, `16-google-sheets`; `inspect_exports.py` |
| Everyday navigation/editing | Budget at 1440×900 and 900×900; 26 | Pass: pointer/keys, distant cells, range selection/fill, formula-bar Escape/Enter, real copy/paste, history, dialog cancellation/focus return, scroll and continued edits. Native clipboard diagnostics are separate and excluded from this count. | `14-navigation-1440`, `14-navigation-900`, `19-native-clipboard` |

All 14 families were exercised, with **195 conservatively counted meaningful
actions** across the matrix, including six explicit boundary-failure/recovery
actions and six Sheets-origin exchange actions. The separate three-action
clipboard diagnostic is excluded, as are preview paging and opening the library
menu. No coverage percentage is inferred from these counts.

## Ranked findings

### F1 — P1: insertion silently discards the final populated record

**Class:** data loss and incorrect dependent summaries. Newly exposed practical
workflow defect; not listed in `known-gaps.md` at the assessed revision.

1. Open independent `analysis.xlsx`; Sales has 120 IDs, ending with `S0120` in
   A121, and revenue `4355.20`.
2. Select A2 and run Insert rows above.
3. Expected: retain all records, or refuse the insertion before changing data.
   Actual: only 119 IDs remain; `S0120` disappears. `gridRows` remains 121.
4. Undo restores the exact document. Redo, autosave and reload retain the loss.

This is not an artifact of a large sheet. XLSX import sets grid rows to the
larger of the default 100 and the imported extent. Structural `AxisSplice`
keeps a fixed size and maps insertion overflow to no destination. Its low-level
test explicitly tests discarded overflow; that is implementation evidence,
not proof of safe product behavior for a fully populated imported grid.
References and Pivot source ranges can also shrink when the final covered
coordinate is discarded. In the combined sales task, the refreshed summary
excluded the newly entered final row and returned a plausible old total.

Owning paths: `packages/workbook-xlsx/src/xlsx-codec.ts`,
`packages/workbook-runtime/src/internal/axis-splice.ts`,
`packages/workbook-runtime/src/features/structural-cell-positions.ts`.

Focused desired-behavior regression:
[`structural-overflow.regression.ts`](fixtures/practical-workflows/structural-overflow.regression.ts).
At the assessed baseline it fails with `committed`, three grid rows, values
`["ID","first-sale"]`, missing `last-sale`.

**Recovery:** undo immediately or reopen the intact original. **Assessment
workaround:** `analysis-padded.xlsx` supplies spare rows and repeats the pivot
task without losing the final sale. This does not make the unpadded route safe.
The approved T3 fix now refuses this insertion before mutation, retains all 120
IDs and revenue `4355.20`, and preserves the exact native document through reload.
The reproducer passes by asserting that rejection leaves every record intact.

### F2 — P2: partial range moves are refused around filters and aggregate references

**Class:** missing supported combination, with unhelpful browser failure text.
The guards exist in code; this assessment does not label their refusal as
incorrect arithmetic or silent data loss.

Open `operations.xlsx`, Orders; Cut F2:H2 and Paste at F4 (or another location).
The browser reports **“The operation failed. Please try again.”** and leaves
the document unchanged. The focused runtime reproduction explains the first
refusal: `invalidRangeMove`, “Range move source intersects a worksheet range
filter.” Even after removing that filter, the partial intersection with
`SUM(H2:H62)` is refused: “A formula reference partially intersects the moved
range.” Merely having a worksheet filter region is sufficient; its criteria
need not hide any rows.

**Expected practical task:** relocate an invoice's calculation cells while its
summary follows them. **Actual:** direct task unavailable. Retrying unchanged
does not help. **Workaround:** clear the filter and move the complete referenced
calculation block F2:H62 to N2. This passes the focused headless reproduction;
the browser journey retains the corresponding control and checks.

[`range-move.regression.ts`](fixtures/practical-workflows/range-move.regression.ts)
preserves the desired partial-move expectation as a known failure;
`--workaround` runs the supported full-block route. Rejected moves are checked
for exact document preservation. Broader source/destination combinations are
not claimed to be supported.

### F3 — P2: CSV preview places its all-text control outside the dialog viewport

**Class:** usability. Newly observed on the ten-column, 60-contact input.

Open `contacts.csv` at 1440×900. The raw preview's fieldset/table extends beyond
the modal. The all-text button's measured bounds were x=`1415.36..1607` in a
1440px viewport, while the body remained 1440px wide. Browser native click
could not make it actionable. The screenshot shows preview content extending
over the background sheet, outside the modal edge.

**Expected:** preview columns scroll within the dialog and import choices stay
reachable. **Workaround:** focus the all-text control with keyboard navigation
and press Enter; the TSV all-text import then succeeds, preserving numeric and
boolean-looking fields as strings. Per-column Text choices, cancellation and
ordinary import work. This is a layout failure, not evidence that imported
field strings were changed.

Evidence: `contacts-preview.png`, `05-contacts.evidence.json`; reproduction
input `contacts.csv`. No CSS or browser styles were modified during the check.

## Known limitations and untested routes

- Reload starts on the first visible sheet. This is documented transient
  navigation state, not cell loss. Reopening helpers explicitly reactivate the
  sheet and then verify/edit it.
- Manual pivots retain their captured result until Refresh. The tested source
  changes and explicit refresh produce the expected new totals. The existing
  source-changed status is available; this is not counted as a stale-calculation
  defect.
- Native saves are the lossless contract. XLSX retains the tested semantics
  with compatibility diagnostics; unsupported advanced content is outside this
  acceptance claim. `A1#`, implicit intersection, QUERY/external data functions
  and other [documented gaps](known-gaps.md) were not newly implemented or
  exhaustively re-audited.
- The actual Sheets fixture is the retained official quickstart export, with
  provenance and SHA-256 recorded beside it. **Import from a Sheets-exported
  file is tested. A resave through the live Google Sheets application is
  untested.** Generated openpyxl fixtures are not described as Sheets exports.
- Independent file readers validate export structure/caches, not an Excel or
  LibreOffice UI resave. No uncertain Excel-specific parity claim was promoted
  without an actual probe. OS file-picker dialogs, hardware IME/touch and other
  browser engines are outside this assessment's executed routes.
- No user-visible latency figures are inferred from test/polling durations.
  The existing [unresolved WebKit frame observation](performance.md#unresolved-webkit-selection-observation)
  remains unresolved and separate. No performance optimization was attempted.

## Recommended next three product tasks

1. **Resolved: make insertion safe at the materialized grid boundary.** The
   owner approved atomic rejection, with owning-layer coverage for imported
   extents, formula and Pivot state, history, native files and browser reload.
2. **Make partial move constraints usable.** Support the ordinary filtered and
   aggregate-referenced move where its semantics can be defined, and surface a
   precise refusal with a working recovery path for remaining unsupported cases.
   The current generic retry message is insufficient. This is a bounded
   structural/reference task, not a proposal for another runtime rewrite.
3. **Contain the CSV preview and pin import choices inside the modal.** Keep
   horizontal scrolling in the preview, with visible all-text/cancel/import
   controls; verify the 10-column fixture at normal and narrower desktop widths.

## Validation record

- Baseline revision: `e8279768924e085d1a85e5e83f290d2f6c328460`; work stayed on
  `rust`. Production source unchanged.
- Build: `npm run build` once; successful. `index.html` SHA-256
  `87cff6863375d8a49570512896eedc488b58b1d124489e0ef1737ac852e3bd84`;
  `msheet-runtime-DeIFc_0x.js` SHA-256
  `45bdb4414e90936275a1ab299618fa9005bfa8d85ffdb0263cf745f0f5620738`.
- Browser: Bun.WebView through disposable headless Chrome 155.0.8059.84,
  CDP 1.3, ephemeral storage, loopback production server; 1440×900 and 900×900.
  Bun 1.3.12 (`700fc117`), macOS 26.2 arm64 (25C56). Each workbook is disposable;
  actual downloads use freshly recreated family directories. All macOS
  pasteboard flavors are saved/restored. No real external link is opened.
- Final broad production browser run: **18 journeys passed, zero harness
  failures**, 195 conservatively counted actions. This includes tests confirming
  the observed defects and the explicit workarounds; it does not imply the
  defects are fixed. Browser production bundle and input fixtures stayed fixed
  while test-control timing/visibility issues were diagnosed.
- Supplemental existing production integration passed (one test / 139
  assertions): CSV-imported HYPERLINK text remained literal; deliberately entered
  and XLSX-imported formulas calculated; LET-bound links navigated to a controlled
  loopback server through target edits, copy/fill, exact undo/redo, native/XLSX
  reopen and reload. No real external service was contacted. Its shared test
  harness starts an unused Vite server; every observed application page in the
  integration is the compiled production entry, with no additional build.
- Focused owning-layer checks: session eight files / 22 tests; runtime six
  files / 33 tests; workbook-XLSX four files / five tests, all passed. A broader
  workbook-XLSX run also passed 65 files / 276 tests; an over-broad session
  command was interrupted and is not counted as validation.
- `npm run verify:change` passed: app typecheck and 168 files / 1,136 tests;
  corpus-base check passed its selected case (19 other corpus cases skipped by
  that gate); changed-test lint and untested-source check passed. Mutation
  testing was not run, per owner policy. `npm run check` passed separately.
- The two explicit desired-behavior regressions above remain failing on this
  revision. The full-block move workaround passes. Passing normal checks do
  not override these observed failures.
- Independent `inspect_exports.py` passed: native gzip/version envelope,
  XLSX text IDs, LET spelling, formulas, numeric caches, style/filter/freeze,
  non-frozen formula hyperlink metadata, 60-row CSV and Sheets-origin export.
- Reusable browser runner, generation script, independent oracle, two focused
  regression scripts and export inspector are retained. Generated screenshots,
  task ledgers, canonical documents, downloads and command logs are under
  `.tmp/practical-workflows/` and `.tmp/practical-*.log`.
- Skipped: full repository `npm test`, full release/E2E suites, capacity/stress
  fixtures, large-workbook benchmarks, exploratory performance work, external
  application resaves. No assertions or bundle budgets were relaxed.
