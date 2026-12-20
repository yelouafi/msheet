# @msheet/workbook-xlsx

The msheet-specific bridge between `@msheet/xlsx` and the canonical
`WorkbookDocument` from `@msheet/workbook`.

Use `workbookXlsxAdapter` for the generic byte-oriented adapter contract, or
`parseXlsxWorkbook` / `serializeXlsxWorkbook` when structured XLSX compatibility
warnings are needed directly. This package owns application compatibility
decisions; neither workbook nor session depends on it.

ST_Xstring decoding belongs to the standalone XLSX codec. The adapter retains
decoded value characters and owns runtime name compatibility: rejected sheet
names receive deterministic underscore substitutions and collision suffixes,
with formula references rewritten after resolving format references to sheet
IDs. Invalid decoded defined names, table/column names and empty Pivot names
are skipped with warnings. The workbook remains loadable. Standalone export
warnings for replacements in ordinary XML fields are also returned as adapter
diagnostics.

Its tests focus on mapping supported records, intentional approximation/loss,
diagnostic translation, and a small set of externally-authored end-to-end
fixtures. XLSX package validity and broad vendor-corpus coverage belong to
`@msheet/xlsx`.

## XLSX filter loss policy

Date groups are represented as `oneOf.dateGroups` and round-trip through range
and table filters, including groups mixed with plain values and blank inclusion.
Classification uses `getCellTemporalKind` on the authored resolved format;
conditional formatting does not affect date groups. Imported cells carry their
own style (including an explicit default), so they mask axis formats.

Import drops an entire criterion column when any part cannot be represented:
date groups msheet cannot read (`dateGroup`), non-Gregorian calendar groups
(`calendar`), unsupported AlternateContent extensions (including their fallback),
dynamic/ranking/icon filters, extra custom comparisons, multiple criterion types,
unsupported wildcards, missing color DXFs, non-finite thresholds, and values that
match no body cell (e.g. formatted numbers such as `1,234`). Gregorian calendar
variants, `none` and an absent calendar are accepted. Display-text matching
through number formatting remains deferred. After import, Reapply on a column
whose selected value matches a non-General number cell (`0.00`, `#,##0`, ...)
shows rows Excel hides because msheet matches values rather than display text.
No diagnostic fires for this limitation.

A group column must have a date-classified evaluated body cell matching a group
(`unmatchedDateGroup` otherwise). With groups present, date cells match only
through groups; literal alternatives apply to non-date cells. Literal inference
and rounded-value overlap checks exclude date-classified cells (including inherited
axis formats) in columns with groups. Every body row
visible in the source file must match the complete core criterion; disagreement
causes
`unverifiedDateGroup`. This one-directional check uses source row hidden bits,
including outline-hidden rows, and does not attribute hidden rows to criteria.
A stale file with a visible cell edited after filtering therefore drops the
column: this is the safe direction. These checks do not extend to plain value
or custom columns. Group verification costs body rows × groups per column.

In 1904 workbooks, a cached formula in a date-group column makes the column
`epochFormula` ("formulas whose results change in msheet's date system"):
its normalized cached serial cannot verify the result after
recalculation in the runtime's 1900 epoch. Literal date cells remain supported.
Normalization can also change the selected section of a conditional number
format (for example `[<1]m/d/yy;0.00` at serial `0.5`); a group that then matches
no date cell is safely dropped as `unmatchedDateGroup`. Preserving that original
format-section classification is a known 1904 limitation.

Other represented columns remain active. The standalone reader records format
losses in `autoFilter.unsupportedColumns`; the adapter owns cell-dependent losses
and carries one unmapped-column set through mapping and hidden-row attribution.
Value matching uses only the runtime's data body (excluding headers and table
totals). Text matches case-insensitively before numeric/boolean inference. An
uncached formula anywhere in the body makes a values list or numeric custom
equal/notEqual comparison lossy with `unverifiedValue`, even if a literal or
cached value matches: the formula result may round to the same displayed value.
For text custom comparisons, an uncached formula cannot verify a match when no
literal or cached value matches. The codec does not calculate formulas.
Numeric values lists and custom equal/notEqual
comparisons are lossy when another body number rounds to the raw filter value
at its stated decimal precision; number formatting is not evaluated.
Date comparison thresholds use the same workbook-epoch conversion as cells.
Fractional or imprecise date thresholds are lossy because runtime date predicates
compare whole days; any fractional numeric body cell also makes a date-mapped
comparison lossy. Custom numeric thresholds on date-time formatted columns in
1904 workbooks are dropped because the cells shift to the 1900 epoch while the
numeric threshold does not. Time-only cells are not epoch-shifted, so their
numeric thresholds remain represented.

Color filters are dropped with `unmatchedColor` when no body cell's own format
matches the criterion as msheet evaluates it. Conditional-formatting colors are
not considered. A column with both direct matches and CF-only matches remains
represented and may differ from Excel.

A lossy region receives no hidden-row snapshot. Excel's hidden rows stay manual
and survive strict native reload. Applying represented criteria later clears
manual hides in that body and evaluates only the remaining criteria. An inactive
region cannot Reapply. Import emits one `tables-and-filters` consequence diagnostic
per affected region, naming the region, table if applicable, columns and losses:
“Rows Excel hid stay hidden, but msheet will not re-evaluate those criteria.
Reapplying, changing or removing this filter unhides them; only the remaining
criteria are then evaluated.” With no represented criteria, the range-filter
wording is “Changing or removing this filter unhides them.” An inactive table
filter instead says “Changing this filter or unhiding the rows shows them.”
Removing it is a no-op.
Lossy columns are listed in column order. When the prepared runtime's sheet filter mode is false, it adds:
“SUBTOTAL counts manually hidden rows because the sheet is not in filter mode.”
This refers to SUBTOTAL functions 1–11; functions 101–111 still exclude manual hides.
The predicate comes from the runtime's public read-only
`readSheetFilterMode(document, sheetId): boolean`, using the prepared document;
criteria in a header-only table do not enable filter mode.
The public bridge adapter shares the consequence wording but omits the SUBTOTAL
clause, since it has no prepared runtime filter mode.

Export writes the remaining criteria and hidden rows, with no new consequence
diagnostic. On XLSX reimport, a remaining represented owner takes every hidden
body row into its snapshot under the one-bit rule; rows outside stay manual.
The dropped criterion is absent and generates no consequence diagnostic again.

## Regional short-date number formats

| XLSX identity | msheet cell display format | Export |
| --- | --- | --- |
| Built-in 14 | `m/d/yy` | Built-in 14, code `m/d/yy` |
| Built-in 22 | `m/d/yy h:mm` | Built-in 22, code `m/d/yy h:mm` |
| Custom `m/d/yyyy` | `m/d/yyyy` (literal) | Custom number format |

The same mapping applies to conditional-format DXFs and Pivot measure formats
where built-ins are supported. The standalone codec preserves built-in identity;
regional interpretation belongs to the adapter and cell display layers. As an
approximation, a custom (id ≥ 164) `m/d/yy` or `m/d/yy h:mm`, in any case, is
normalized to the regional built-in code: Excel's own Format Cells entry treats
these codes as built-ins. Other custom codes retain literal meaning. Custom
Pivot measure formats still use General in the semantic definition with the
existing diagnostic, while materialized cells retain their custom format.

## Regional settings on runtime import

`RuntimeWorkbookXlsxAdapter` and `prepareRuntimeXlsxWorkbook` accept
`RuntimeXlsxImportOptions.importSettings`: partial regional `WorkbookSettings`,
excluding `workbookName`. The adapter copies this input; import validates it
before decoding or progress and rejects invalid/unknown fields with `TypeError`.
Omitting it retains the runtime defaults. Validated settings belong to the
imported document before its first recalculation; XLSX formula grammar and text
cells remain unchanged. Native document loading is independent of this input.
XLSX export still warns that non-default workbook preferences are not preserved.

Cached-result comparison retains the first differing pair per formula and its
per-sheet warning. One workbook-level `regional-settings-hint` appears when at
least one digit-bearing text pair differs only in decimal/grouping punctuation
(dot, comma, ordinary/nonbreaking/narrow nonbreaking space or apostrophe), with
equal digit sequences, and no other digit-bearing text pair disagrees. Other
result kinds do not block it. Skipped comparisons never produce this hint.
The cached-diff CLI accepts regional flags and records the effective settings
in its report, using the same separator predicate.

## Workbook color links

Complete 12-slot source palettes and genuine ordinary font/fill/border references
(including tints) survive XLSX and native saves. Source font0 color becomes the
workbook's default text specification. Incomplete schemes import no palette;
usable references source-resolve to RGB, with existing loss/unresolved diagnostics.
Exports always include an explicit palette (Office 2013–2022 when absent), and
old native documents without a text default export concrete black. Theme fonts
and effects are defaults only, not source-theme preservation.

Separate ordinary XLSX fonts are full records. When a cell changes bold, italic,
size or another font property without an authored color, export materializes the
same raw workbook default ColorSpec into that font, with one loss diagnostic.
Explicit RGB and theme references, including equal-looking colors and tints, win
unchanged. Native saves retain raw absence. XLSX therefore preserves later palette
value edits, but materialized colors no longer follow changes to the default
specification itself (v1 exposes no such command).

Import uses read-only font/XF provenance: a non-font0 full font with absent or
automatic color becomes explicit black when the workbook has a text default.
One diagnostic records that later default changes and computed HYPERLINK blue no
longer reach those cells. Font0 cells keep inheriting, and unresolved explicit
colors are never mistaken for automatic colors. Imported hyperlink elements are
excluded from black materialization; colorless hyperlinks retain the existing
presentation approximation with a diagnostic. Export also leaves their fonts
colorless, using evaluated hyperlink targets for formula links, never formula
text scanning or captured blue. Excel named hyperlink styles remain unsupported.

### Rich text

Literal text imports complete each non-empty rPr against workbook font 0, then
retain only overrides relative to the cell's own imported XF font. A nonzero font is complete:
absent bold, italic, underline and strike mean off; absent size, family and colour
fall back to font 0. Runs with missing or empty rPr inherit the cell font before
the first run with recognised font properties; afterwards both use font 0.
A sequence containing only missing or empty rPr therefore uses the cell font
throughout. Empty runs are removed, adjacent equal fonts merge, and a single
fontless run becomes plain text. Scheme is ignored on import, as for cell fonts.
Double and accounting underlines become a single underline with one `rich-text`
diagnostic per sheet; outline, shadow, condense and extend effects are dropped
with another. Text mismatches drop formatting with a per-sheet diagnostic;
formulas, spill caches, supported pivot report cells and non-text values never
receive runs or rich-text diagnostics. Export leaves leading fontless runs bare
and completes fonted runs and every subsequent fontless run against the actual
registered cell XF font, then the writer's shared font-0 constants and workbook default text colour (or black). It always writes size,
colour and rFont for fonted runs, preserves superscript/subscript, and never
writes rPr scheme, which would let Excel substitute a theme font.

CF/DXF colors, filter/sort criteria, tables, Pivot defaults, charts, tabs and MRU
remain concrete. CF theme references source-resolve with loss diagnostics.

Chart export materializes current series and pie/doughnut category colors as
concrete RGB using the shared chart presentation helpers. Authored component
colors remain authoritative; missing line/scatter marker outlines use the current
white default. This covers range, explicit, combo, Scatter, Bubble and PivotChart
series. Native chart authoring is unchanged. XLSX reimport makes those current
colors explicit: the original implicit/default or custom chart palette behavior
for future series and categories is not retained. Series/categories subsequently
added in Excel may use Excel theme accents. Custom chart palettes retain a
future-series/category loss diagnostic.

XLSX data-point styles (`c:dPt`) are positional; native category styles are keyed
by category line (see the workbook-runtime README). Export resolves each line with
the runtime predicate against the exported point cells, counting only cells inside
the chart source, and writes it at that point's index. A line whose category is not
in the exported data (for example, outside the current source) is dropped with a
warning. Import keys each point's style by the line of its source cells at that
index (label and every series value). When those cells are not on one line, the
style is dropped with a warning. In particular, categories and values on different
rows lose their point colors on import. When several points share one category line
(for example, a one-cell first Doughnut ring beside a row-oriented ring), only the
first point's style is imported, with a warning. Export bounds come from the chart's
range or table source. A named source is exported as its current range. PivotCharts
and charts without a reconstructable source keep positional styles.

Chart text, axis, gridline and background defaults have no shared canonical color
read model. They remain Excel defaults, with one warning per chart sheet when
dk1 or lt1 differs from the Office palette and implicit defaults may be visible.
Office/default and accent-only palette changes do not produce that warning.
Excel 16.114 acceptance with raw-theme dk1 red and lt1 pale yellow changed
implicit axis/legend text, gridlines and chart background; the title stayed
black and fixed series swatch colors were preserved. These component defaults
remain an interchange limitation, without future-series color guarantees.

Fixed table/Pivot recipes live here; standalone XLSX carries generic custom-style
names, flags, elements and concrete DXFs. Our styles are recognised by their
actual definitions and table/pivot flags, not names alone. Recognition accepts
Excel’s omission of empty second stripes and default stripe size 1; changed RGB,
non-default stripe sizes and additional meaningful roles remain unsupported. Unsupported custom
styles retain approximation diagnostics. Pivot colors share core's fixed renderer
palette. Only fixed header recipes supply font colors; Pivot body/totals inherit
font0, including linked workbook defaults. Explicit authored cell fonts remain
authoritative. Pivot style-role and font0 precedence remain incompletely verified
in Excel. The role mapping follows Microsoft's
[TableStyleElement definitions](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xls/5c1d12a9-01db-4471-897a-e2d2875980c5).

Pivot cache type flags describe the union of dictionary and actual record values.
The standalone writer preserves dictionaries, inline/indexed record encoding and
order, Pivot definitions and createdVersion 3. A synthetic default subtotal item
is emitted only when that field's subtotals are enabled. Optional extrema and
`longText` remain omitted.

[The repair fixtures](test-data/pivot-export-repair/README.md) retain original
unrepaired exports, exact repair logs, generating steps and Excel-authored
references. Desktop Excel 16.114 acceptance covers the one-field minimal,
numeric-row, date-row and ordinary two-row-field/two-measure shapes, including
source edits and refresh; retained Excel saves also cover reimport and continued
editing. Excel may normalize layout. Advanced numeric/date grouping and empty
cache exports remain unverified in desktop Excel. Headless tests and schema
validation alone do not establish Excel's no-repair acceptance.

## Excel legacy cell calculation meaning

Excel can remove explicit `@` when saving an edited formula in its legacy
implicit-intersection dialect ([Microsoft's Formula/Formula2 contract](https://learn.microsoft.com/en-us/office/vba/excel/concepts/cells-and-ranges/range-formula-vs-formula2)).
The runtime adapter translates verified ordinary
cell formulas to explicit `@` after canonical formula normalization. The standalone
decoder preserves ordinary versus CSE array versus dynamic-array kinds; shared
formulas are expanded to each cell's coordinates first. Cell-local dynamic-array
metadata matters, not the presence of a workbook metadata part or a cached result.
Both array kinds, including singleton arrays, keep array evaluation. Native saves
retain the resulting authored syntax; runtime evaluation rules are unchanged.

In XML, plain `<f>` is ordinary; shared `<f t="shared">` records expand before
semantic mapping. `<f t="array" ref="…">` is an array record, upgraded to dynamic
array only when that cell's `cm` index resolves to recognized `XLDAPR` metadata
with `fDynamic="1"`. An unrelated dynamic cell's metadata cannot upgrade an
ordinary formula. Array extent size or a cached numeric answer cannot classify it.

The bounded translation covers direct/qualified cell ranges, scalar arithmetic,
ABS/SQRT, ROUND, ROUNDDOWN, FIXED, CONCATENATE, MID, YEAR, MONTH and DAY
scalar arguments, SUM/MAX range arguments, SUMIF range arguments with scalar
criteria, SUMPRODUCT's array context, IF scalar conditions and reference
branches, 2/3-argument INDEX over direct references with scalar selectors,
ROW and SEQUENCE. Arithmetic inside SUM still intersects range operands; SUM's bare ranges remain ranges. Existing explicit
`@` operands retain their array computations intact. Excel-edited fixtures and
production browser/native/XLSX reopening check results and continued edits,
separately from untouched-resave controls.

This is **partial** legacy-formula compatibility. Value arrays in scalar slots
(including arithmetic containing arrays), IF value-array branches, names,
structured references, other calls and unverified INDEX/reference compositions
retain the entire formula unchanged with one bounded per-sheet warning. A call can return a range even with scalar-looking arguments;
the absence of range tokens does not prove safety. Mixed value-array arithmetic
requiring a selected reference also remains unverified by this import mapping.
Cache-difference warnings remain independent diagnostics, never a source of
calculation intent.

A cell formula the import cannot parse is not an implicit-intersection finding:
it gets its own generic warning. Formula text stays unchanged.

Only cells are translated. Table generation templates, defined names, validation,
conditional formats and Pivot caches keep their existing contracts. If translated
cells belong to a calculated/custom-total table column, import warns that its
unchanged template makes filling/expansion unverified. Correct current cells do
not establish future table-generation fidelity. Fixed legacy CSE extents still
use the documented dynamic-spill approximation and retain that warning.

## Row and column formats

The standalone XLSX codec owns axis `styleIndex` records; this adapter owns their
meaning and losses. Column styles and enabled row styles map once per source
record to canonical core runs, independent of widths and the finite grid. The
whole-format R1 order is authored cell format, row, column. Materialised Excel
intersections remain cell records. Style-only A:XFD is one run and creates no
cells or dimension entries. Style-only axes never enlarge the finite grid.
Excel never writes style-only `<col>` records: width-bearing columns still expand
widths per column and grow the grid, retaining the existing dimension cost.
Overlapping column styles are clipped in O(k log k), with later source records
winning; one diagnostic counts each later overlapping source record once.

Axis borders and centerContinuous horizontal alignment are dropped with
`unsupported-cell-style` diagnostics prefixed **Axis formats**. Counts are source
axis records per category, not covered coordinates. Other fields visible to the
existing cell-style mapping reuse its loss categories with that prefix. The
standalone reader's existing warnings remain for unsupported XML it already
omits; the adapter does not retain extra source fields to attribute them to axes.
Separate axis fonts share the ordinary-cell color policy: absent/automatic colors
import as explicit black under a workbook text default; export copies that raw
default into separate fonts without a text color. These losses also warn with
source-record counts. Raw input runs remain unchanged.
Value cells whose mapped format is undefined (including nonzero default-equivalent
XFs, `s=0` or absent) in styled areas receive a counted
warning: Excel displays the default style while msheet inherits the axis until
RC-S2's explicit-default marker. Enabled row styles mapping to nothing crossing
styled columns are also counted. Empty `<c/>` records are dropped by the standalone
reader and remain uncounted. Both empty explicit-default cells and `row s=0`
crossings show the axis format until S2.

Export sweeps style/dimension boundaries into maximal equal column segments,
writes styled empty rows with `s` and `customFormat="1"`, and gives records
without authored formats their R1 style index. No column span is expanded for
styles. Default-valued formats use a distinct explicit default XF (zero indent)
to retain coverage over the other axis. Fall-through manual links keep colorless
fonts; inherited formula links use theme `hlink` with a diagnostic so reopening
does not replace blue with automatic black. Formula destinations remain computed.
Pivot output inside styled areas currently exports unfilled, a known gap.
Rows require one XML record per styled row; existing per-index dimension
and outline representations retain their own costs. Clip text export losses
count emitted axis records. Inferred number formats are ordinary sticky formats
and export without an ownership-loss warning. See the full
[compatibility policy](../../docs/xlsx-compatibility.md#row-and-column-format-policy).
Editing inheritance/explicit defaults remain RC-S2; print fill runs and selection
tint remain RC-S3. This slice does not change print.

## Imported insertion and dimensions

Worksheet `sheetFormatPr@defaultRowHeight` is honoured as stored, even without
`customHeight`. Heights are converted from points to integer pixels and clamped
to the native minimum row height; inexact conversion produces the existing
`dimensions-approximated` warning. Explicit row heights remain independent.
Export preserves a stored sheet default and writes `customHeight="1"`.
`zeroHeight="1"` is a loss (`default-hidden-rows`): default rows remain visible.
A sheet without `sheetFormatPr` shows 24px rows in msheet but about 20px in Excel;
export continues to omit `sheetFormatPr` when the native default is absent.

Inserted rows copying the preceding row's height, font-derived standard heights
when `customHeight` is absent, and recomputing non-custom heights from content
on load remain deferred, as do `defaultColWidth` / `baseColWidth`. New sheets
keep their absent 24px default; inheriting a workbook standard is deferred.
Preventing explicit custom-height rows from auto-growing and converting imported
font sizes from points to rendering pixels are also deferred.

Native saves preserve exact grown grid dimensions and default-grid high-water
marks. XLSX reopening derives dimensions from owner extents with the import
minimum of 100 rows and 26 columns: an otherwise blank grown tail normalizes away.
Content, footer, owner and formula positions survive supported whole-axis insertion;
this does not make XLSX a lossless native substitute.

The untouched [Reigate asset register](test-data/imported-insertion/README.md) pins
all 474 IDs and 8,562 original cells. Headless tests cover row/column insertion,
exact history, native dimensions, XLSX positions and continued-edit recalculation.
Production browser regressions use the real file input and UI commands, including
native/XLSX reopening and continued editing, the original Sales insertion case
and an authored-cell rejection at the actual worksheet hard limit.

DV list references import one cell, range, whole column(s) or whole row(s)
through the formula-language parser, preserving relative and mixed `$` flags and
explicit full-height endpoints (`C1:C1048576` remains distinct from `C:C`).
Reference letters and sheet names are canonicalized; `formulaAnchor` is the
bounding-box top-left of all sqref regions, independently of region order.
Import now drops a qualifier naming the host sheet, matching Excel (a later copy
to another sheet resolves there). Other sheet qualifiers retain the real sheet
name and quoting. Export uses x14 whenever the stored formula contains `!`;
unqualified references use standard validation. Literal lists, named ranges,
static INDIRECT flattening and unsupported-source diagnostics are unchanged.

Bound/diverged reference lists export as exact split per-region rules without a
warning. For example, inserting a cell at A2 into an A1:A3 `H1:H3` list exports
A1:A2 with `H1:H3` and A3:A4 with `H2:H4`. Relative and mixed reference lists use
the same formula-anchor rebasing and non-reversible-reference warning as other
formula validations below.

Unbound conditional formats and formula validations translate every condition
formula from `formulaAnchor` to the bounding-box top-left of all exported areas,
Excel's implicit anchor (which can be outside coverage). Import stores that anchor
explicitly for both CF and DV. If translating
back cannot recover the original references, export writes the translated formula
(including any resulting `#REF!`) and emits a `conditional-formats` or `data-validation` loss warning;
caller-specific results may change. Native saves preserve the original anchor.

All bound independent CF and DV rules, finite or edge-reaching, export through
formula runs. Hash buckets use copy-relative endpoint offsets, retaining absolute
parts. If the structural key normalizer cannot handle an accepted formula (for
example a dynamic range endpoint), its run gets a private group with its own
anchor and unchanged formula. Members merge only after translating to the union's
bounding-box anchor and back without reference loss; changed anchors recheck existing members.
The 65,534 limit caps exported groups, not cells or runs. Each candidate comparison
and translated formula slot charges `maxDependencyEdges` against the export's
calculation limits. Failed export leaves the committed native edit available.

CF/DV import accepts column (`C:C`, `$C:$D`) and row (`5:5`, `$5:$7`)
sqref forms as plain worksheet coordinates; export always writes explicit
endpoints. Grid growth pools all CF and DV ranges, independently of rule or
family. For each axis, ranges with exactly the same cross-axis span are sorted
and overlapping or touching intervals are merged into connected components.
A component ending at the worksheet edge contributes no growth on that axis;
every other component contributes its end plus one. Different cross spans never
merge, and each range still contributes its cross-axis extent (C:C counts column
C). The work is O(n log n) per sheet.

Hyperlink grid growth is per record, unlike CF/DV's pooled connected coverage.
On an axis ending at the worksheet edge, a hyperlink contributes its start plus
one to grid growth; on the other axis it contributes its end plus one. After all
sources fix the grid, edge axes are clipped to that grid before applying the
100,000-cell expansion cap. Finite hyperlinks retain their full extent. Clipping
emits one `hyperlinks` warning per sheet: "Hyperlinks covering whole rows or
columns were applied only to cells inside the imported grid." Frozen panes grow
the grid to at least the frozen count plus one on each frozen axis.

Export still writes one hyperlink record per cell. The standalone writer caps
records at 65,530 and checks overlap in O(n²) time, so a large whole-column link
can import successfully but fail export. Coalescing identical adjacent cells
into range records is a known follow-up. A sheet already at full height or width
(for example from a whole-column merge or a width set through XFD) can still
exceed the 100,000-cell import expansion cap with an edge hyperlink.

Excel wraps relative references beyond the final worksheet row/column. msheet
retains `#REF!` instead. This includes list sources: relative `C1:C1048576`
on A1 resolves to that explicit range, but A2 has a `deletedRange` list error;
`C:C` remains a whole column and `$C$1:$C$1048576` remains absolute.
This known semantic divergence affects edge cells; no
per-export warning is emitted. The [Excel scratch fixtures](test-data/whole-rule-ranges/README.md)
pin whole/edge import, explicit export, bounding-box anchors and split rules.

## Quarterly-report regression input

`test-data/quarterly-report/stanton-q1-original.xlsx` is the unchanged
Stanton-under-Bardon Parish Council 2025/26 Q1 budget monitoring workbook,
downloaded on 2026-10-19 from the council's
[budget-monitoring page](https://www.stantonunderbardonparishcouncil.gov.uk/budget-monitoring)
([direct XLSX](https://web-cdn.org/s/1242/file/Finance/Budget-Monitoring/25-26/Budget-Monitoring-End-of-Q1.xlsx?r=24830)).
SHA-256: `e9fda8ea7eee1afbb11295492a4c332cafe75fea12c0091416750d6dde2bcad9`.
This is published operational data, not a generated test workbook.

`stanton-q1-repair-required.xlsx` preserves the exact failing browser export
from production revision `89a13d3ea341cd9c82583a5e9510b2f05d87bdd8` after changing
E6 to 225.68 and F7 to 1600. SHA-256:
`3f81ef2d76ae198498346c6642fe55fb62f0c2200dbe9912061505d9dae8b1b0`.
The owner explicitly requested retaining this regression reproduction on
2026-10-20. **It is intentionally invalid for Excel: never replace it with a
recovered or regenerated workbook.** Open disposable copies for probes.

Excel 16.114 requires repair of the failing export. Source custom number format
165, used by Q21:Q53, ends with an escape character (U+005C) followed by a space
(U+0020). The failing export drops only the final space, leaving an incomplete
escape. Restoring the exact original format code in `xl/styles.xml`, with every
other archive part unchanged, makes a diagnostic copy open normally in Excel.
The Open XML SDK accepts the failing archive, so schema validation alone cannot
establish this Excel expectation. The source remains untouched; Excel recovery
is not a successful export regression result.

The original format's UTF-8 bytes are
`232c2323302e30305f203b5b5265645d5c2d232c2323302e30305c20`;
the known-bad export's are
`232c2323302e30305f203b5b5265645d5c2d232c2323302e30305c`.
The significant suffix is `5c20` (escaped space), versus `305c` (zero, dangling
escape). Keep both fixtures byte-for-byte; their hashes and affected cell styles
are asserted by `quarterly-number-format-source.test.ts`.

To reproduce the original failure, import the untouched source into production
revision `89a13d3ea341cd9c82583a5e9510b2f05d87bdd8`, edit E6 to 225.68 and F7 to
1600, then export XLSX. Open a disposable copy of the preserved failing export
in Excel 16.114 to observe recovery. For the corrected path, repeat those two
edits and export with the fixed build: the custom format must retain its final
escaped space and Excel must open directly. Expected controls include Q6 =
-296.49, Q7 = -4111.07, O18 = 31442.33 and P18 = 44824.85.

The corrected production export was verified directly in Excel 16.114 without
recovery. A further Excel edit of F7 to 1500 recalculated Q7 to -4211.07 and P18
to 44724.85. Repeat this optional macOS acceptance check on a disposable export
with the two original edits already applied:

```sh
osascript packages/workbook-xlsx/external-tests/quarterly-report-excel.applescript /absolute/disposable/export.xlsx
```

The probe checks C5/E6 black font colors and the numeric controls, edits F7,
checks recalculation and closes its copy without saving. Run it without accepting
any Excel recovery prompt: workbook
existence alone cannot certify direct opening if someone intervenes. A recovery
prompt is a failure; never substitute a recovered file.

The headless regression imports the original, applies these runtime commands,
saves/loads native bytes strictly, exports/reimports XLSX, and checks the exact
format at all 33 Q21:Q53 cells, all 178 formula texts, and numeric total controls.
Number-format source whitespace is semantic (including escaped, padding and
fill spaces); nonempty source is preserved verbatim. Empty and whitespace-only
format drafts retain their existing clearing behavior. Already-corrupted formats
are not heuristically repaired.

Display interpretation preserves nonblank format source, including literal edge
whitespace; the regression checks corrected positive and negative display after
native/XLSX reopening. This does not establish general Excel display parity or
new verification of chart/pivot format paths. The same regression also pins C5/E6 to
resolved black text with retained dk1 references and no fill through import, strict native reopen and XLSX
exchange. Numeric theme references retain their source slots through XLSX/native
saves and resolve against the source palette. The known bad export retains its
explicit white RGB; previously imported RGB is not heuristically repaired.
Other XLSX compatibility policies remain unchanged; schema validation does not
replace the production browser export and actual Excel open check.

The subsequent theme-color mapping repair was also checked in production:
C5/E6 remain visibly black through native/XLSX reopen and reload. The fresh
export opens directly in Excel 16.114, where the probe confirms black C5/E6,
the original numeric controls and further-edit recalculation. Both preserved
fixture hashes remain unchanged.

Elapsed number formats import as temporal time sources with ISO input spelling.
Their serial values are elapsed day counts, so the 1904 date-system calendar
offset does not apply (for example `1.5` under `[h]:mm` retains `1.5` and input
`1900-01-01T12:00:00.000Z` in either date system). This source classification
does not change numeric values or XLSX date-column filter detection.


## Excel 1900 calendar

See [core’s Excel 1900 calendar contract](../core/README.md#excel-1900-calendar).

The adapter uses Excel-calendar conversion for `t="d"` cells and pivot-cache
ISO dates: 1900-01-01 → 1, 1900-02-28T18:00:00.000Z → 59.75,
1900-03-01 → 61 and 2024-01-01 → 45292. Serial 0 exports the reparsable
ISO date 1899-12-31. Ordinary numeric cells remain serials; the 1904 offset
policy is unchanged. Offset-less ISO datetimes are read as UTC; explicit
offsets are honored (for example, `2024-01-01T06:00:00` → 45292.25 and
`2024-01-01T06:00:00+03:00` → 45292.125). The standalone reader rejects the fictitious
1900-02-29 in `t="d"` cells as an invalid Gregorian ISO date, before adapter
conversion. The standalone cell reader rejects `1900-02-29` before the chart
cache sees it; `spreadsheetml-charts.ts` itself would map it through `Date.parse`
to 61 (deferred). Excel writes serials for fictitious-leap-day cells, rather than
`t="d"` dates; direct codec support does not imply archive-reader support.
