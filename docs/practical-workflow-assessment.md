# Practical spreadsheet workflow assessment

Original assessment (historical), 2026-10-19, branch `rust`, production revision
`e8279768924e085d1a85e5e83f290d2f6c328460`.

## Current status

The historical findings and action counts describe that original baseline.
The public real-workbook rehearsal below records the newer revision separately.
F1 is resolved by
the subsequent bounded insertion fix `3d1b2ff2` on `rust`: overflowing row/column and table
insertions reject atomically instead of discarding authored cells. Headless
regressions cover batch rollback, derived results, history and native bytes; the
production browser regression checks visible rejection and unchanged saved data
after reload. The subsequent safe-insertion slice grows whole-axis insertions
sparsely up to worksheet hard limits. Headless regressions now cover unpadded
Sales/Reigate success, exact history and continued edits after native/XLSX reopen;
production browser regressions pass for Reigate, Sales, actual hard-limit
rejection and the earlier Operations structural route. Hard-limit authored-cell
loss still rejects atomically, and partial-shift/move restrictions remain.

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

## Public real-workbook rehearsal at current rust

**Compatibility rehearsal, human evaluation pending.** On 2026-10-19, the clean
`rust` baseline was `89a13d3ea341cd9c82583a5e9510b2f05d87bdd8`.
The owner requested representative online inputs. Three published operational
workbooks were downloaded without modification, then imported into disposable
browser libraries. Their authors did not participate. Tasks below are hypothetical
agent-authored scenarios inferred from the files' documented purpose, not accounts
of their authors' actual working habits. No personal folders/accounts were searched,
no testers contacted and no workbook uploaded. The initial rehearsal added no
workbook binaries; the subsequent owner-approved R1 repair retains the public
Stanton original and exact failing export as regression fixtures.
The unused 21-row Amber Hill register was screened out in favour of the larger
catalogue. There are no generated substitutes or capacity tests in this rehearsal.

### Inputs and provenance

| Local input | Published purpose and source | Shape and bounds |
| --- | --- | --- |
| `foxton-budget.xlsx` | [Foxton Parish Council finance](https://www.foxton-pc.gov.uk/finance), published 2024/25 budget. The file's Read Me explicitly instructs changing the reserve to fine-tune the required precept. [Direct XLSX](https://www.foxton-pc.gov.uk/uploads/foxton-budget-2024-to-2025-8.xlsx?v=1753901823). | Read Me plus 55-row Budget Calc; 242 populated cells, 23 formulas. |
| `stanton-monitoring.xlsx` | [Stanton-under-Bardon budget monitoring](https://www.stantonunderbardonparishcouncil.gov.uk/budget-monitoring), published 2025/26 Q1 workbook. The publisher describes quarterly review of income/expenditure and corrective action. [Direct XLSX](https://web-cdn.org/s/1242/file/Finance/Budget-Monitoring/25-26/Budget-Monitoring-End-of-Q1.xlsx?r=24830). | 134 rows, 26 columns with populated content; 638 populated cells, 178 formulas. Source column metadata extends to XFD; this was retained, not manufactured. |
| `reigate-assets.xlsx` | [Reigate & Banstead asset register dataset](https://www.reigate-banstead.gov.uk/downloads/file/7119/asset_register_dataset_october_2024). [Direct XLSX](https://www.reigate-banstead.gov.uk/download/downloads/id/7119/asset_register_dataset.xlsx). Page URL says October 2024; the actual tab is **Asset Register Dataset November**. It is a published land/property catalogue, not an order fixture. | 474 asset records, header, blank row and report footer through row 483; 21 populated columns, 8,562 populated cells, zero original formulas. |

All are below 20,000 populated cells and 5,000 formulas. Exact source SHA-256s
and download URLs are pinned in
[`real-workbook-reference.py`](../apps/msheet/tests/webview/real-workbook-reference.py).
The downloader rejects a changed public source instead of silently accepting it.
Copies remain under `.tmp/real-workbook-pilot/originals/`; source workbooks are
never rewritten. This sample has three distinct jobs but only UK local-government
publishers. Private expense trackers, orders and actual recurring user habits
remain unrepresented.

### Task cards and observed outcomes

Use the **goal** column as the participant card. Hide the outcome, findings and
automation scripts during the person's first attempt. All results below are
**automation/agent inspection**, including the agent-controlled Excel probes.
There are no owner-use or other-user observations and no assistance-rate claim.

| Workbook | Goal card | Rehearsal outcome and independent control |
| --- | --- | --- |
| Foxton | Budget grass cutting at £2,350 and find the revised total payments. | **Completed independently (automation).** E11 changes from 2,100 to 2,350; E33 becomes 20,775. |
| Foxton | Set the emergency reserve to £5,000 and find the precept required. | **Completed independently (automation).** E55 is 11,785.75: original 11,035.75 + 250 expenditure + 500 reserve. |
| Foxton | Save the revised budget, reopen it and assess a further £100 reserve increase. | **Completed independently (automation).** Exact native document reopens; XLSX opens in msheet and Excel 16.114 without repair. Excel reads E11=2,350, E52=5,000, E55=11,785.75. Subsequent msheet edit to E52=5,100 gives E55=11,885.75 and survives browser reload. |
| Stanton | Record June bank interest of £225.68 and assess the annual variance. | **Initially completed with a workaround (agent).** Formula-bar entry and saved-data inspection established O6=225.68 and Q6=-296.49. After the R2 mapping fix, the repeated production journey shows the amounts directly in the grid; no recolouring was applied. |
| Stanton | Reduce July PSDF forecast income to £1,600 and assess its effect. | **Initially completed with a workaround (agent).** P7=15,200 and Q7=-4,111.07, independently derived from source Q1 actual 5,312.93 and budget 24,624. The repeated journey after the R2 fix retains these controls with visible amounts. |
| Stanton | Review the quarterly report's actuals and forecast directly in the grid. | **Initially blocked; R2 resolved on 2026-10-20 (automation/visual inspection).** C5/E6 now display black on white after import, native reopen, XLSX reopen and reload. Fresh Excel output also reports black font RGB (0,0,0). Human evaluation remains pending. |
| Stanton | Save the report, reopen it in msheet and exchange it with Excel for continued work. | **Initially blocked; R1 and R2 resolved on 2026-10-20 (automation).** Native reopens exactly. The corrected production XLSX opens directly in Excel 16.114 with black C5/E6 and Q7=-4,111.07; a further July edit to 1,500 in Excel yields P7=15,100, Q7=-4,211.07. |
| Reigate | Mark asset A00001 as no longer occupied by the local authority, preserving its identifiers. | **Completed independently (automation).** M2 becomes `N`; UPRN A2 remains numeric 68,170,412 and B2 remains text `A00001`. |
| Reigate | Prepare a count of assets in Banstead. | **Completed independently (automation).** New W1 label and W2 `=COUNTIF(H2:H482,"Banstead")` give 74, independently counted in the original file. The range includes footer rows with empty H cells, not extra assets. |
| Reigate | Make space for another asset above the second record. | **Blocked by a known limitation.** Inserting at A3 would displace the populated row-483 footer beyond the fixed grid and is refused. The entire saved document stays identical. No spare rows were added and the footer was not removed. |
| Reigate | Save the catalogue and summary, reopen them, then move A00001's town from Banstead to Redhill. | **Completed independently (automation).** Exact native reopen; msheet and Excel open the exported XLSX normally. Excel reads numeric UPRN, text asset ID, `N` and count 74. Editing H2 after msheet XLSX reopening changes the count to 73; reload retains it. |

### Ranked findings and reproductions

**R1 — P1, new persistence/interoperability failure: Excel repairs the exported
quarterly report (historical finding; resolved 2026-10-20).** Import untouched Stanton Q1, change E6 to 225.68 and F7 to
1600, download XLSX and open a disposable copy in Excel 16.114. Expected: normal
open retaining the supported content, with compatibility warnings describing
intentional losses. Actual: “We found a problem with some content” followed,
after recovery on a separate disposable copy, by “repairing or removing the
unreadable content”. The source opens normally; Foxton and Reigate exports also
open normally. The export notice only mentions approximate column/row dimensions.
It does not explain the repair requirement.

The recovered Stanton copy still reports O6=225.68, Q6=-296.49, P7=15,200 and
Q7=-4,111.07. This is **not proof that everything survived repair**. No recovered
file was saved or substituted for the download. The removed/repaired XML part
was not established during the initial rehearsal; this did not establish arithmetic
corruption. The untouched source and unrepaired browser download are retained.
The complete failing path and Excel prompt are sufficient to block this exchange
route. Native/msheet reopening remains separately successful.

The subsequent investigation isolated core cell-format normalization: `trim()`
removed the final escaped space from source custom number format 165, leaving a
dangling backslash in the exported styles. Restoring only the original format
code makes a diagnostic copy open normally in Excel. The repair preserves
nonempty number-format source verbatim; blank drafts still clear the format.
The [owning regression notes](../packages/workbook-xlsx/README.md#quarterly-report-regression-input)
pin the untouched original and exact failing browser download, their hashes and
source-format bytes. Already-damaged files are not heuristically repaired.

Core, runtime/history, strict native and XLSX regressions cover preservation,
including all 33 affected cell formats, all 178 report formula texts and literal
total controls. A fresh production browser import/edit/native-save/reopen/XLSX
journey passed. Independent XML/openpyxl checks confirmed the exact format,
formulas, cell types and totals. That fresh export opened directly in Excel
16.114 without recovery; editing F7 from 1600 to 1500 recalculated Q7 to -4211.07
and P18 to 44724.85. The disposable Excel copy was closed without saving.
`npm run build`, `npm run check`, `npm run verify:change` and the unchanged
bundle-budget gate passed for this repair. Those checks resolved R1; the
subsequent R2 repair and its separate verification are recorded below. R3 and
human usability evaluation remain open.

**R2 — P1, presentation/interoperability defect: black source amounts import
as white (historical finding; resolved 2026-10-20).** On baseline `89a13d3e`,
open untouched Stanton Q1; navigate to A5 to reveal row labels, then
inspect C5 (precept actual 9,978.27) and E6 (bank interest 205.68). Excel reports
black font RGB (0,0,0) for both in the source. Source styles use theme index 1;
msheet's saved imported cells have `textColor: '#ffffff'`, with white background.
The browser screenshot confirms invisible amounts. The app-exported copy, after
Excel recovery, reports white RGB (255,255,255) for the same cells, so this is
also persisted presentation loss. The three import warnings cover rotation/
shrink-to-fit, printer settings and dimensions; none explains invisible numbers.

The cause was numeric SpreadsheetML indices being applied directly to a palette
in DrawingML named order. The shared resolver now translates numeric slots
`lt1, dk1, lt2, dk2` into the source palette's named order; accent and hyperlink
slots retain their positions. The parser's palette order and named chart lookup
remain unchanged. This retains concrete-RGB import and its diagnostics without
changing the workbook color model. Explicit RGB and intentional white stay
authored colors; no heuristic repairs previously imported RGB. Reimport the
untouched source instead.

Independent literal custom-palette tests cover all twelve numeric slots in
fonts, fills and borders, plus inherited/differential styles, conditional-format
colors, MRU colors and tabs. They include low-slot tints, system-color fallbacks,
white/RGB controls and named chart colors. Five manual mapping mutants were
caught; no existing oracle was regenerated. The real report regression retains
both fixture hashes and the R1 number-format/formula/total assertions.

The production quarterly journey shows C5=9,978.27 and E6=205.68, then 225.68 after
editing, as readable black amounts through import, native/XLSX reopen and reload.
Independent XML/openpyxl checks confirm concrete black RGB, preserved content
and number formats. The fresh export opened directly in Excel 16.114 with C5/E6
font RGB (0,0,0), correct totals and successful further-edit recalculation; the
disposable copy was closed without saving. Build, unchanged bundle ceilings,
repository checks and the affected change gate passed; the Codex challenge found
no verified issues and staff review approved the mapping. This resolves R2's
color defect. Human evaluation remains pending; that rehearsal did not assess
number-format whitespace display.

Navigating to A5 reveals the initially horizontally cropped labels; that cropping
is not counted as a separate lost-label defect. The stored labels are intact.

**R3 — imported catalogue insertion: implemented and verified in the production
browser.** Whole-axis insertion above A3 grows
Reigate to 484 rows, preserves all 474 IDs and 8,562 original cells, moves the
footer to A484, and extends the summary to `COUNTIF(H2:H483,"Banstead")` = 74.
Adding the new Banstead asset gives 75; subsequent native/XLSX reopen and edits
recalculate 74/75. Column insertion, exact undo/redo, native dimensions and XLSX
extent normalization have headless coverage. The production UI journey and the
existing real-workbook pilot both pass. Separate production checks cover the
original Sales insertion, sparse actual-hard-limit rejection and the earlier
Operations row/column, undo/redo and move-restriction cases. The historical blocked
result in the task table describes the original rehearsal.
### Human sessions still to run

No participant sessions occurred. Discoverability, satisfaction, confidence,
hint use, abandonment and perceived latency are **unobserved**, not successful.
An owner pilot is also pending. For each workbook, give a person its untouched
copy and the goal cards above. Let them attempt each goal before revealing a
constraint or workaround. Record first attempt, independent completion, exact
hint if any, workaround, uncertainty, return to Excel/Sheets, and whether the
saved result survives reopening. Label owner use separately from another user.
Stop a route on suspected loss and return to the untouched original. The owner
can supply different goals or a reference version if these inferred scenarios
do not reflect the intended users' real work.

### Current recommendation: at most three product tasks

1. **Run the human pilot on the corrected imported workflows.** Runtime,
   persistence and production-browser checks cover the approved capped-growth
   policy; discoverability and independent human task completion remain unobserved.

These remaining recommendations are not authorization to implement fixes. The
initial rehearsal made no production changes. The subsequent owner-approved
R1 slice preserves its failing download, and the subsequent owner-approved R2
slice corrects numeric theme-color mapping. No performance or budget changes
were made. Historical F2 partial-move restrictions remain known;
they did not arise in these tasks.

### Reproduction and validation

Retained scripts:
[`real-workbook-pilot.test.ts`](../apps/msheet/tests/webview/real-workbook-pilot.test.ts),
[`real-workbook-reference.py`](../apps/msheet/tests/webview/real-workbook-reference.py),
[`real-workbook-excel.applescript`](../apps/msheet/tests/webview/real-workbook-excel.applescript).
Use bundled Python with openpyxl for the independent reader:

```sh
python3 apps/msheet/tests/webview/real-workbook-reference.py --download
npm run build
MSHEET_REAL_WORKBOOK_PILOT=1 bun test apps/msheet/tests/webview/real-workbook-pilot.test.ts
python3 apps/msheet/tests/webview/real-workbook-reference.py --exports
# On macOS with Excel, pass a separate disposable copy, never an owner workbook:
osascript apps/msheet/tests/webview/real-workbook-excel.applescript /absolute/disposable/copy.xlsx
```

For the initial rehearsal, the production app was built **once**, successfully.
`index.html` SHA-256:
`753d672d505ba4ebad26c52737ae1904ecf001fb99083892f20b666fbfc6a91a`;
`msheet-runtime-BLrG7Bi8.js` SHA-256:
`d9df70a3c22efa5e3a5e4e661d83f446d520dcb04aa5b7ad01562877d5be11dc`.
Browser: ephemeral Bun.WebView Chrome 155.0.8059.84, CDP 1.3,
Bun 1.3.12 (`700fc117`), macOS arm64, 1440×900. Normal production entry/assets
were served on loopback; file inputs, name box, formula bar, command finder and
native keys/pointers performed operations. Saved-library bytes were read only
for assertions; no session/runtime/IndexedDB mutation bypassed the UI.

The initial three browser journeys passed their **data/persistence assertions**, while
recording the blocked insertion and report contrast task. They do not assert an
Excel acceptance pass. The independent reader compares all **9,442 original
populated cells**, all 201 formula texts and original cached results on import;
on export it checks preserved literals/types/formula texts across all original
cells plus the task-specific caches, including Stanton's total actual income
31,442.33 and remaining forecast 44,824.85. Native reopening and browser reload compare
the complete document. XLSX reopening compares authored content and scalar values
across every sheet. The edited outputs use no added padding or removed content.
Screenshots, downloads, reader results and task evidence are disposable artifacts
under `.tmp/real-workbook-pilot/`. Reusing a runner is not a new input campaign.

During the initial rehearsal, Excel 16.114 independently read Foxton and Reigate output controls; it confirmed
Stanton's source/export color difference and the repair failure. Its recovery
did not include a saved resave or exhaustive loss audit. Source cached values
are useful references, not proof of every Excel-specific calculation rule.
No unclear Excel-specific expectation was promoted to a pass. No latency claim
is inferred from automation duration. The
[WebKit selection observation](performance.md#unresolved-webkit-selection-observation)
remains unresolved and separate. Full release, capacity and performance gates
were not run.

Repository validation: `npm run check` passed. The initial `verify:change`
passed the corpus control, changed-test lint and app typecheck, but failed the
existing CSV dialog test at
`WorkbookDelimitedTextImportDialog.dom.test.tsx:147`: after file replacement,
Escape had not removed the dialog within `waitFor`'s deadline. The other app
checks passed. Running that entire test file alone then passed all seven cases.
No test or production source was changed to obtain that result. This gate
observation is separate from the workbook findings and does not establish a
CSV bug in one of the rehearsed XLSX journeys.
One full `npm run verify:change` rerun with the browser rehearsal finished then
passed: corpus control, changed-test lint, affected app typecheck/tests and
untested-source check. The initial failure remains recorded above; no budgets,
timeouts or assertions were relaxed.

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
The initial bounded T3 fix refused insertion before mutation. The subsequent
safe-insertion slice grows the unpadded sheet to 122 rows, retains all 120 IDs
and revenue `4355.20`, and moves the summary to J3. Headless native/reload and
continued-edit checks pass, as do the updated production smoke and assessment routes.
Actual hard-limit authored-cell overflow remains an atomic rejection.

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

- At the time of this assessment, reload started on the first visible sheet and
  helpers reactivated it. The later [local working-position slice](known-gaps.md#local-working-position)
  restores sheet/selection/scroll in the same browser library; exchanged files
  do not carry that local view state.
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

## Historical recommendations at the assessed baseline

This original list is preserved as evidence. Items 1 and 3 are now resolved;
item 2's explanations improved while partial moves remain restricted. The
current rehearsal recommendations appear above.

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
