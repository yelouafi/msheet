# Runtime import regression fixtures

## Explicit intersection through Excel resave

`explicit-at-excel-exchange.json` retains these three XLSX files byte-for-byte as
base64, following the existing fixture-container convention.

`explicit-at-app.xlsx` was authored through the production browser at `8279056c`
on 2026-10-20: A1:A3=11;22;33, D2=`=@A1:A3` (22),
E2=`=ROW(@A1:A3)` (2), then Download XLSX. `explicit-at-excel-resaved.xlsx`
is that file opened in local Excel 16.114, Calculate Full Rebuild, Save As XLSX,
without formula edits. It preserves `_xlfn.SINGLE` and both results.

`explicit-at-excel-edited.xlsx` starts from the same app export. In Excel,
clear D2, re-enter `=@A1:A2`, and enter `=@A1:A3` in G2 (formula2), then
Calculate Full Rebuild and Save As XLSX. Excel displays 22 in D2/G2, but saves
bare legacy `A1:A2` / `A1:A3` formulas with cached 22. E2 retains SINGLE and 2.
The runtime adapter now restores explicit intersection for these ordinary cell
formulas, giving 22 without an erroneous spill, then recalculating after edits.
Untouched saves remain a separate control. Do not regenerate
these real application files with the runtime. The test also retains the passing
untouched-save control, so fresh exports do not imply arbitrary resave fidelity.

`legacy-excel-contexts.json` retains additional actual Excel 16.114 edits/saves
(2026-10-20), starting from that same app export. `contexts-excel-edited.xlsx`
uses Formula2 entries to contrast `SQRT(@range)` (ordinary after save),
`@SQRT(range)` (singleton dynamic array with SINGLE), SUM, ROW, INDEX,
SEQUENCE, an actual CSE X2:X4 formula and an absolute shared G10:G20 group.
`contexts-legacy-entry.xlsx` enters through Excel's Formula (IIE) setter and
reads Formula2 translations; it pins arithmetic inside SUM versus SUMPRODUCT.
`contexts-branch-index.xlsx` distinguishes IF condition contexts and scalar
INDEX selectors. `contexts-array-arithmetic.xlsx` pins array constants and the
separate unsupported IF-array boundary. `contexts-shared-fill.xlsx` uses Excel
Fill Down from G10; G11:G20 saves as a relative shared group, selecting A11=110
at G11 rather than reusing the anchor coordinate.

`browser-excel-edited.xlsx` is a fresh production-browser export opened, edited,
recalculated and saved in Excel. Excel changes A2 to 64 and spill size K1 to 2,
and re-enters D2/G2/H2/R2 through Formula2. H2 is saved as ordinary
`SQRT(A1:A3)` = 8. Q2 and R2 both save expression `SUM(A1:A3*2)`, with Q2 a
singleton dynamic array = 216 and R2 ordinary = 128. This identical-expression
control proves why formula kind matters independently of cached values. The
browser reimports this saved file, edits A2 again, exercises spill recovery,
undo/redo and both file reopen routes. No Excel recovery was accepted.
`browser-second-excel-edited.xlsx` repeats that exchange from the app's next
export, with a real Excel precedent edit to A2=100 (Q2=288, R2=200), followed by
another production reimport/edit and native/XLSX reopen. The Source/Report
companion, `source-report-excel-edited.xlsx`, starts from the selected-read
production-browser export: Excel re-enters `=@Source!A1:A3` in Report D1 and
changes Source A1 to 60. It saves D1 as ordinary `Source!A1:A3`, while Source
A2 remains `Report!D1`. Import and a further edit to 70 keep all four
direct/IF/LET/LAMBDA report results and the feedback cell correct.

Unknown call contexts, complex IF conditions, unverified INDEX forms and mixed
value-array/selected-reference arithmetic remain unsupported, with unchanged
whole formulas and a bounded warning. These fixtures preserve Excel's answers
even for those cases; a diagnostic is not a compatibility fix.

## Earlier runtime fixtures

These three workbooks preserve the inputs previously authored by the old workbook
engine inside the runtime adapter tests. They were captured with the same full
formula preset as the original Vitest setup. Do not regenerate them from the
current runtime: the bytes are independent inputs for current import behavior.

- `import-stale-formula-cache.json`: A1=10, A2=SUM(A1,2) with deliberately stale
  cached value 999, and A3=1/0. Import must recalculate rather than trust caches.
- `import-pivot-owners.json`: Amount header and value 10, fixed range source/field
  IDs, and Report Pivot anchored at F1. Import must restore owners and records.
- `import-table-overrides.json`: Sales table with Tea/Coffee rows, quantities 2/3,
  amounts 6/12, and Amount sum total. Its column definitions deliberately disagree
  with stored cells: Amount calculation is [@Qty]*2, Qty total is custom COUNTIF,
  and Qty total cell is blank. Import must retain metadata and explicit overrides;
  export must preserve cells and warn about the lost underlying total definition.

Original test sources and initial capture attempt are archived in
`docs/workbook-xlsx-import-fixture-retirement-1007.json`. The corrected generator,
original test setup and authoritative fixture hashes are in
`docs/workbook-xlsx-import-fixture-capture-1007.json` at the repository root.
These are focused msheet adapter regressions; the standalone XLSX corpus remains
owned by `packages/xlsx`.

JSON containers hold base64-encoded XLSX bytes, verified byte-for-byte against
the captured binary files whose hashes are archived above.

## Chart export loss references

`chart-loss-oracle.json` captures the five independently authored old-engine XLSX
exports used by runtime-xlsx-loss-parity.test.ts: nonnumeric Scatter categories,
missing Bubble Y, missing Bubble size, omitted Bubble labels, and extra Pie series.
Each record includes the authored chart, exact export warnings, expected part count
and base64 XLSX bytes. The test still compares entire parsed documents/warnings,
checks actual chart part counts and Pie series count, and verifies source ownership.
Do not regenerate these references from the runtime under test. Original source,
capture generator, test setup and fixture hash are archived in
`docs/workbook-xlsx-chart-loss-retirement-1008.json` at the repository root.

## Public workbook references

`public-workbook-oracle.json` contains the original old-engine re-export results
for the public suite's styled core grid and hyperlink/note/thread cases. It was
captured through the same parse → old-engine reload → export sequence formerly
used by the shared parity helper. Current commands author the live fixtures;
current adapter import/re-export is compared against these complete independent
parsed references, with exact diagnostics and input ownership checks retained.
Original source, capture generator and fixture hash are archived in
`docs/workbook-xlsx-public-retirement-1014.json`. Do not regenerate this oracle
from the runtime under test.

## Shared codec/Pivot adapter references

`shared-adapter-oracle.json` records all 59 invocations of the original shared
adapter oracle across its 56 codec/Pivot call sites, including loop variants.
Each record contains the full input XLSX, independent old-engine reload/re-export
XLSX, export warnings and additional expected diagnostics. Stable call labels use
the original source filename/line as identifiers; moving a call does not require
renaming its label. The helper matches the complete decoded input and refuses
unknown inputs before comparing complete decoded output and diagnostics.

Original callers/helper are archived in
`docs/workbook-xlsx-shared-oracle-retirement-1016.json`; successful instrumentation,
call-site inventory and fixture digest are in
`docs/workbook-xlsx-shared-oracle-capture-1016.json`. Current tests never construct
the old engine through this helper. Changes to inputs or intended behavior require
reviewed independent expectations, not regeneration from the runtime under test.

The export references incorporate the every-cell-formula dynamic-array policy
by changing only ordinary formula markers and adding the metadata part and its
links. Historical expressions, cached values and all other parts remain the
independent oracle. The affected references are public core-grid A4; shared
table totals B4/C4 (`365`, input/output), protection A2 (`953`, input/output),
and resolved shared formulas A2/B2/A3/B3 (`2985`, output only). The legacy shared
formula input remains unchanged so its normalization and warning stay covered.


`codec-empty-document.json` is the original empty old-engine persisted document,
captured once in cleanup 1025 before removing engine-only fixture setup. It is
input data for format mapping and malformed input tests, not a current runtime
factory or expected output generated by the implementation under test. The
capture test, source digest and fixture SHA-256 are archived in
`docs/workbook-xlsx-codec-metadata-retirement-1025.json`; the capture succeeded in
`.tmp/cleanup1025-capture.log`. `createEmptyCodecDocument` clones it per caller.
Do not regenerate it from the current runtime to hide representation differences.


`codec-table-seed.json` and `codec-filters-seed.json` retain the original authored
bridge documents immediately before the codec tests' explicit raw mutations.
They were captured from the original old-engine setup in cleanup 1027; both tests
passed during capture (`.tmp/cleanup1027-capture.log`). Original source is in
`docs/workbook-xlsx-codec-table-retirement-1027.json`; instrumented source and
fixture SHA-256 values are in `docs/workbook-xlsx-codec-table-capture-1027.json`.
The clone helpers preserve test ownership. Keep the tests' raw mutations visible:
they deliberately exercise missing total cells and independently persisted filter
state. Do not replace these inputs with runtime normalization.

Note: the `docs/workbook-xlsx-*-retirement-*.json` and `*-capture-*.json` provenance files cited above were removed in the docs cleanup; recover them from git history if the original capture evidence is needed.
