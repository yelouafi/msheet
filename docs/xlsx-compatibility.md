# XLSX Compatibility Baseline

Updated: 2026-08-19

Status: ExcelJS baseline plus an opt-in first-party core/everyday codec with external gates

This matrix describes the safe XLSX interchange baseline. It covers
`.xlsx` workbooks only; legacy `.xls`, macro-enabled `.xlsm`, and binary
`.xlsb` files are not accepted.

## Outcome vocabulary

- `preserved`: imported and exported as durable spreadsheet meaning.
- `approximated`: mapped to the closest supported representation with a
  compatibility warning where the difference matters.
- `flattened`: visible content is retained but richer semantics are removed.
- `opaque-preserved`: not mapped into workbook semantics, but original OOXML
  parts are copied byte-for-byte when the caller retains the import envelope.
- `unsupported`: not represented in the runtime model; recognized content
  produces a structured warning.

## Codec status

`parseXlsxWorkbook` and `serializeXlsxWorkbook` remain the app's current
ExcelJS-backed compatibility codec. The explicit
`parseXlsxWorkbookFirstParty` and `serializeXlsxWorkbookFirstParty` APIs now
exercise the first workbook-owned vertical slice without changing app behavior.

Opaque drawing preservation is explicit and transient. A first-party parse of
a worksheet drawing layer that contains no successfully imported semantic
chart or image returns `roundTripEnvelope`; callers that want lossless
pass-through must supply that token on export:

```ts
const parsed = await parseXlsxWorkbookFirstParty(bytes);
const output = await serializeXlsxWorkbookFirstParty(parsed.state, {
  roundTripEnvelope: parsed.roundTripEnvelope,
});
```

The envelope stays outside `PersistedState`, so raw OOXML never becomes durable
workbook meaning. It retains the complete drawing relationship subgraph,
including chart, relationship, and media parts, byte-for-byte. This covers
shape-only layers, unsupported chart families, linked images, and embedded
image formats outside the semantic PNG/JPEG/GIF subset. Omitting the envelope
drops that unsupported content. Adding a semantic chart or image to the same
worksheet invalidates the opaque drawing layer and returns a `sheet-objects`
warning rather than silently overwriting either representation. Drawing parts
that mix successfully imported chart/image objects with unsupported objects
are not yet opaque-preserved.

The first-party slice currently preserves sheet order, names, visible/hidden
state, gridlines, frozen panes, merges, shared and inline strings, numbers,
booleans, literal errors, ordinary formulas, cached formula results, common
cell styles and borders, number formats, temporal values under both Excel date
systems, dimensions, and hidden axes. Shared formulas are canonicalized into
equivalent per-cell formulas. Legacy arrays and metadata-backed dynamic arrays
map to the durable spill model, and dynamic export includes Office workbook
metadata. Data-table formulas flatten to cached values with a warning. It emits
structured warnings for richer features that are not mapped yet. Theme/system
colors, indexed palettes, tint/shade, and relevant `xf` inheritance now resolve
to concrete cell styles. Workbook MRU custom colors map to the existing durable
18-color palette and write through `styles.xml` without retaining an OOXML theme
graph. Workbook/worksheet-scoped rectangular names and
formula/constant defined names now map to the durable named-range model.
Ordinary range-backed column, bar, line, area, pie, doughnut, and scatter
charts now map through first-party drawing and chart parts without using cached
chart values as durable data. Direct-RGB chart/plot/series/point fills and
lines, transparency, line dash and width, line/scatter markers, title/legend/
data-label typography, data-label formats, and detailed primary category/date/
value axes now travel through the same workbook-owned neutral records. Multiple
OOXML chart groups, per-series chart types, original series order, and paired
primary/secondary axes now map to the durable combo-chart model as well.
Theme-linked, system, and preset solid chart colors resolve to concrete RGB.
DrawingML tint, shade, luminance-modulation, and luminance-offset transforms
are applied in document order before the color is flattened, with a
compatibility warning because the source color link is not durable.
Gradient chart fills flatten to their midpoint RGB/transparency, while
percentage patterns blend foreground and background colors by their declared
density. Both return a compatibility warning and export as deterministic solid
fills because the durable chart model does not yet retain native gradients or
patterns.
Formula-linked string and numeric chart caches are validated on import and
regenerated from current worksheet cells on export, including cached formula
results and positional gaps, without becoming durable chart data.
Worksheet filter ranges and first-party table definition parts now map to the
durable filter/table models. Table relationships, bounds, columns, headers,
totals, calculated-column formulas, custom total formulas, filter affordances,
and style flags read and write without routing through ExcelJS. Active filter
criteria and sort state remain an explicit lossy boundary: current hidden rows
survive and the codec returns a compatibility warning.

Conditional-format rules now use workbook-owned neutral records and direct
SpreadsheetML `conditionalFormatting`/`cfRule` plus `styles.xml` `dxf`
read/write. The first-party path preserves rule priorities, stop-if-true,
literal text rules, duplicate/unique rules, all four average variants,
relative dates, color scales, basic data bars, and the supported differential
font/fill/alignment/number-format surface without routing through ExcelJS.

Data-validation rules now follow the same first-party path. Standard
SpreadsheetML and Office 2010 `x14:dataValidations` records map to the durable
list, boolean, numeric/date/time/text-length, and custom-formula model. Literal,
same-sheet, cross-sheet, and named-range list sources round-trip; cross-sheet
sources use x14 on export. Input/error messages, blank handling, and
allow/warn/reject behavior are retained.

Worksheet hyperlinks now map through workbook-owned cell metadata. External
relationship targets and internal worksheet-range or named-range locations
round-trip with target, tooltip, and display metadata kept separate from cell
content. Imported multi-cell hyperlink ranges expand to durable per-cell links
under the same 100,000-cell safety ceiling used by other expanded features.
Drawing/object hyperlinks and unusual internal-location expressions remain
explicit unsupported boundaries. The ExcelJS app codec still flattens links to
plain cell content and warns on import or export.

Legacy single-author cell notes map through workbook-owned `{ author, text }`
metadata. The first-party codec reads and writes the SpreadsheetML comments
part together with its worksheet relationship and required VML note carrier,
while keeping multiline note text distinct from cell content. Rich-text runs
flatten to plain text with a warning; note shape placement, visibility, and
other VML presentation details are normalized on export.

Office 2019 threaded comments use a separate durable cell thread model rather
than being flattened into legacy notes. The first-party codec preserves the
root/reply hierarchy, participant display and identity fields, timestamps,
resolved state, plain text, and mention ranges through workbook person and
worksheet threaded-comment parts. Assignment, reaction, notification, and
live-presence services are not modeled. The ExcelJS app codec retains ordinary
cell content but drops both note and thread metadata with a warning.

Practical print setup now uses the existing durable worksheet print model in
the first-party codec. Worksheet `printOptions`, `pageMargins`, `pageSetup`,
`headerFooter`, `rowBreaks`, and `colBreaks` map directly, while print areas and
repeating rows/columns use local `_xlnm.Print_Area` and `_xlnm.Print_Titles`
defined names. Orientation, preset/custom paper, preset/custom margins,
actual/percentage/fit scaling, gridlines, headings, multiple print areas, both
manual-break axes, repeating titles, and the supported simple header/footer
fields round-trip. Page order, centering, printer/DPI/copy settings,
first/even-page variants, rich/composite header/footer fields, and partial-axis
breaks remain explicit warning boundaries.

Worksheet edit-safety metadata now follows the first-party path as well.
Passwordless or verifier-backed `sheetProtection` policies map to positive
durable permissions, while cell `locked` and hidden-formula flags travel
through ordinary style records. Passwordless editable ranges and ranges with
legacy or modern password verifiers round-trip. Verifier values are preserved
for compatibility only: worksheet protection is not encryption, and msheet
does not yet prompt for or validate passwords. Identity-based security
descriptors warn and are dropped because the workbook has no user/permission
service. The current workbook engine preserves and authors these policies but
does not yet enforce them during editing; command-level warning/enforcement is
a later session slice.

## Baseline matrix

| Feature | Import | Export | Notes |
| --- | --- | --- | --- |
| Sheet names, order, and visibility | preserved | preserved | Very-hidden sheets are imported as ordinarily hidden and warn. |
| Text, numbers, booleans | preserved | preserved | Numeric values use the workbook's canonical number representation. |
| Dates and times | preserved | preserved | Stored as spreadsheet serials with compatible number formats. |
| Formulas | preserved | preserved | Formula text is canonical A1 syntax; msheet recalculates after import. Unsupported functions remain visible as formula errors. |
| Shared formulas | preserved | preserved | Shared groups import as equivalent translated formulas. Export may use ordinary formulas because sharing is an OOXML storage optimization rather than workbook meaning. |
| Legacy and dynamic array formulas | approximated | preserved | Legacy arrays import into msheet's spill model and warn about the semantic normalization. Dynamic arrays preserve anchor ranges and cached spill values; export writes Office dynamic-array metadata and compatibility-prefixed modern functions. |
| What-if data tables | flattened | unsupported | Cached visible values import with a warning. The formula table is not exported because msheet has no durable what-if table model. |
| Formula cached results | approximated | preserved | Imported cached results are replaced by msheet recalculation. |
| Literal Excel error cells | flattened | preserved | Imported as visible text because msheet does not yet have durable literal-error input. |
| Font family, size, bold, italic, underline, strike | preserved | preserved | Rich text runs inside one cell are flattened to plain text. |
| Text and solid-fill colors | approximated | preserved | Direct RGB is preserved. Theme/system colors, standard or custom indexed palettes, and tint/shade resolve to concrete RGB. The dynamic theme/palette link is flattened and warns; automatic or unsupported theme color forms use msheet defaults. |
| Workbook custom-color palette | approximated | preserved | The first-party codec maps `styles.xml` MRU colors to msheet's normalized, ordered 18-color palette and writes direct ARGB colors. Theme/indexed/tinted MRU entries resolve to concrete RGB and warn; duplicates or excess entries normalize. The ExcelJS codec warns and drops this palette. LibreOffice accepts the generated palette but currently removes this UI-history metadata when it resaves the workbook. |
| Horizontal/vertical alignment, wrapping, indent | preserved | preserved | Rotation, shrink-to-fit, special alignment, and clip behavior are approximated or unsupported. |
| Number formats | preserved | preserved | Excel format codes are retained as display-format strings. |
| Cell borders | approximated | approximated | Common solid, dotted, dashed, double, and width variants are mapped. Diagonal borders are unsupported. |
| Cell-style inheritance | approximated | preserved | `cellXfs` inherit relevant components and alignment from `cellStyleXfs`, including explicit `apply*=false`. Export writes self-contained cell formats rather than retaining named-style linkage. |
| Cell lock and hidden-formula styles | preserved | preserved | The first-party codec preserves resolved `locked` and `hidden` style semantics; cells are locked and formulas visible by default. These flags take effect in compatible consumers only while worksheet protection is active. The ExcelJS app codec warns and drops them. |
| Merged cells | preserved | preserved | Merge anchors and ranges round-trip. |
| Column widths and row heights | approximated | approximated | Excel character/point units are converted to and from grid pixels. |
| Hidden rows and columns | preserved | preserved | Filter-hidden rows also retain their current hidden-row presentation. |
| Frozen panes | preserved | preserved | Split panes are unsupported. |
| Named ranges and defined names | preserved | preserved | The first-party codec preserves workbook/worksheet scope, absolute rectangular ranges, formula/constant/multi-area expressions, and comments up to 255 characters. Hidden names become visible and warn; reserved `_xl*`, generated, orphaned, and special procedure/publishing metadata are not mapped. Non-A1 formula base contexts and external-link parts warn. The ExcelJS app codec remains limited to simple workbook-scoped, single-area ranges. |
| Tables | approximated | approximated | Bounds, names, headers, totals, standard total functions, filter buttons, banding, and first/last-column emphasis round-trip. The first-party codec also preserves calculated-column formulas and custom total formulas; the ExcelJS codec flattens that metadata to materialized cell formulas. Exact table theme colors are approximated. |
| Filter regions | preserved | preserved | Worksheet filter ranges and table filter affordances round-trip. Active criteria and sort state flatten to the current hidden-row presentation and warn. |
| Conditional formats | preserved | preserved | The first-party codec round-trips cell-value comparisons, formulas, literal contains/not-contains/begins-with/ends-with rules, blank/error, duplicate/unique, top/bottom, all four average variants, relative dates, two/three-color scales, basic data bars (including hidden values), priorities, stop-if-true, and supported differential styles. Exact/formula-based text rules and absolute date comparisons are not exported yet. Icon sets and x14 data-bar axes/negative colors remain unsupported; PivotTable scope flattens to its concrete ranges and warns. Conditional-format borders are recognized but not applied by the durable model. The ExcelJS app codec retains its narrower prior subset. |
| Print settings | preserved | preserved | The first-party codec preserves orientation, preset/custom paper, preset/custom margins, actual/percentage/fit scaling, gridlines, headings, multiple print areas, repeating rows/columns, manual row/column breaks, and supported simple header/footer fields. Advanced page order, centering, rendering/printer options, first/even-page header/footer variants, rich/composite fields, and partial-axis breaks warn. The ExcelJS app codec retains its prior limits: custom paper exports as A4, manual column breaks are not exported, and manual row breaks are not imported. |
| Worksheet protection | preserved | preserved | The first-party codec preserves positive operation permissions, passwordless policies, legacy/modern password verifiers, and open or verifier-backed multi-area editable ranges. Identity security descriptors warn and are dropped. Verifiers are compatibility metadata, not encryption; msheet does not yet validate passwords or enforce policy during workbook edits. The ExcelJS app codec warns and drops worksheet protection. |
| Data validation | preserved | preserved | The first-party codec preserves list, whole-number, decimal, date, time, text-length, and custom-formula rules in standard and x14 forms, including multiple ranges, formulas, messages, blank handling, and stop/warning/information behavior. Literal, same/cross-sheet range, and named-range list sources round-trip. Narrow static `INDIRECT` sources are flattened to their currently resolved named range with a warning; arbitrary dynamic list formulas are unsupported. Checkbox presentation is approximated as hidden-dropdown `TRUE/FALSE` validation and warns because Excel has no equivalent cell control. Literal list items containing commas/newlines and lists over Excel's 255-character limit are not exported. IME mode, prompt placement, and explicit dropdown presentation are not retained. The ExcelJS app codec remains unsupported for validation. |
| Hyperlinks | preserved | preserved | The first-party codec preserves external URL/email targets plus internal worksheet ranges and named-range locations. Tooltip and display metadata remain distinct from cell text; structural edits update range targets and named-range renames update name targets. Multi-cell source ranges normalize to per-cell links on export. Drawing/object links and unsupported internal-location expressions warn. The ExcelJS app codec still flattens links to plain text with a warning. Link activation and URL safety remain app-host responsibilities. |
| Notes/comments | preserved | preserved | The first-party codec preserves legacy single-author notes through comments/VML parts and Office 2019 threaded comments through separate person/thread parts. Thread hierarchy, participant identity fields, timestamps, resolved state, plain text, and mention ranges round-trip, including comments on otherwise empty cells. Legacy rich formatting and VML presentation details normalize with a warning. Assignment, reaction, notification, and presence services remain outside the workbook model. The ExcelJS app codec retains ordinary cell content but drops note/thread metadata with a warning. |
| Ordinary range charts | approximated | approximated | The first-party codec preserves column, bar, line, area, pie, doughnut, and scatter chart families; range and explicit series references; titles; legend position/overlay; axis visibility; blank-cell and hidden-data behavior; z-order; and cell-relative anchors. It also preserves direct-RGB fills and lines for chart/plot areas, series, and category points; transparency; line width/dash; line/scatter markers; title, legend, axis-title, and data-label text styles; label formats/separators; and primary/secondary-axis type, title, placement, direction, rotation, bounds, units, number format, logarithmic scale, crossing, and styled gridlines. Supported multiple-group combinations include vertical column/line/area mixes, same-type secondary series, horizontal bar/line mixes, secondary scatter overlays, and dual-axis scatter; global series order is reconstructed from OOXML series indices after type/axis grouping. One-cell, two-cell, and absolute anchors import into the durable cell/pixel anchor; export uses deterministic one-cell anchors. Formula-linked `strCache`/`numCache` snapshots for titles, series names, categories, X values, and Y values are structurally validated on import and regenerated from current cells on export, so stale cached values are never authoritative; formulas remain the durable source. Theme-linked, system, and preset solid colors plus DrawingML tint, shade, luminance-modulation, and luminance-offset transforms resolve to concrete RGB and warn because the source color link is flattened. Gradient fills normalize to midpoint RGB/transparency; percentage patterns normalize by deterministic foreground/background blending; both export as solid fills with warnings. Scatter and categorical series cannot share one axis group, charts containing only secondary-axis series normalize to primary axes with a warning, and circular charts cannot be combined. LibreOffice preserves supported combo groups and scale semantics but normalizes horizontal bar/line secondary-axis placement to its top/right convention on resave. Custom palettes and per-series category ranges warn or normalize. An unsupported chart family is opaque-preserved when its entire worksheet drawing layer has no successfully imported semantic objects; mixed layers remain unsupported. ExcelJS remains unable to preserve charts. |
| Embedded sheet images | approximated | approximated | The first-party codec preserves embedded PNG, JPEG, and GIF payloads, names, title/alternative-description metadata, z-order, and one-cell/two-cell/absolute placement through the durable image sheet-object model. Export emits deterministic media parts, image relationships, and one-cell picture anchors. Images render in the grid and print preview. Cropping, rotation, flips, and image effects normalize to a rectangular stretch with a warning. Linked images and unsupported media formats are opaque-preserved when the entire drawing layer has no semantic objects; mixed layers remain unsupported. ExcelJS remains unable to preserve worksheet images. |
| Fully unsupported DrawingML layers | opaque-preserved | opaque-preserved | Worksheet drawing parts containing only unmapped objects—such as shapes, unsupported chart families, linked images, or unsupported embedded media—and their recursively reachable chart/relationship/media subgraph are copied byte-for-byte when the parse result's transient `roundTripEnvelope` is passed back to first-party export. Opaque objects are not editable or rendered by msheet. Omitting the envelope drops them; adding a semantic chart/image on the same sheet invalidates the layer with a warning. Mixed semantic/unsupported drawing parts remain unsupported. |
| Controls and background pictures | unsupported | unsupported | Form controls, ActiveX controls, and worksheet background pictures produce structured warnings and are not retained yet. |
| PivotTables | approximated | approximated | The first-party codec round-trips local worksheet-range and table PivotCaches plus durable PivotTable definitions for ordered row/column/report fields, item filters, label filters, measure-value comparisons, top/bottom item-count filters, Sum/Count/Count Numbers/Average/Min/Max measures, grand totals, automatic subtotals, compact/outline/tabular layout, label/value sort, show-items-with-no-data, four common percentage calculations, built-in number formats, current style presets, and native date/numeric/manual field grouping. Advanced filters and value sorts may target supported generated grouping fields and collapse back to the durable source field on import. Export deterministically recomputes materialized report cells, shared items, group items, discrete maps, and cache records from current worksheet data. Reports share an OOXML PivotCache when source and grouping signature match; incompatible report-owned groups receive separate caches. Import validates relationships, generated/source field ordering, base/parent references, filter and measure references, auto-sort scopes, group-item indexes, discrete-map widths, declared counts, and optional cache records, then treats cached records and materialized cells as non-authoritative. Repeated labels and custom measure formats remain visible in materialized output but normalize in the semantic definition. Sub-day or explicitly bounded date grouping, multi-day intervals, grouped item-selection filters, calculated/OLAP caches, percent/sum/date or slicer filter families, collapsed hierarchies, advanced formatting, unsupported calculations, and exact style themes warn and flatten to ordinary report cells rather than emitting misleading partial PivotTable parts. LibreOffice preserves manual group membership but normalizes generated field captions (for example, `Region Groups` to `Region2`) and drops advanced filters/value sorts on resave; that normalization is pinned by the external gate. ExcelJS does not preserve PivotTable definitions. |
| PivotCharts | approximated | approximated | The first-party codec imports and exports native `c:pivotSource` bindings by PivotTable worksheet/name and restores the durable identity-based `pivotTableResult` source. Regenerated category/value formulas and caches provide an immediate display snapshot, but the PivotTable binding remains authoritative on import, so stale or redirected chart formulas cannot detach the chart. Export supports non-scatter PivotCharts whose semantic PivotTable definition and projected category/value cells can be emitted as contiguous references; unsupported, empty, non-rectangular, or semantically flattened sources warn and skip the chart. Microsoft Open XML SDK validates the generated PivotChart package. LibreOffice currently retains the PivotTable but removes its PivotChart on XLSX resave; that consumer-specific loss is pinned by the external gate. ExcelJS does not preserve PivotCharts. |
| Slicers and timelines | unsupported | unsupported | Native msheet slicers are not yet mapped to OOXML slicer caches, and timeline parts are not imported. |
| Macros and external links | unsupported | unsupported | Recognized archive parts produce warnings. |
| Unknown/custom XML content | unsupported | unsupported | Opaque round-trip preservation is not part of 2B.1. |

## Safety and warnings

Import validates the ZIP/XLSX envelope before replacing the active document.
Malformed files, workbooks without worksheets, archives over 50 MiB compressed,
archives over 250 MiB expanded, and archives with more than 10,000 entries fail
without changing the current workbook. Named ranges that would force the
current codec to expand more than 100,000 cells also fail before ExcelJS loads
the archive; equally large msheet names are skipped on export with a warning.
The first-party reader applies the same 100,000-cell ceiling to projected
array-formula ranges before creating spill children, worksheet hyperlink
ranges, worksheet note collections, and concrete named ranges before exposing
them to dependency consumers. Print import/export additionally limits each
worksheet to 1,000 print areas and 10,000 manual breaks per axis.
Worksheet protection additionally limits a sheet to 1,000 editable-range
records and each record to 1,000 worksheet areas; malformed booleans,
references, duplicate names, and incomplete verifier tuples fail atomically.

The headless adapter returns structured warning codes for recognized semantic
loss. The app reports warning counts after open and download instead of
silently presenting the operation as lossless. Native `.msheet` remains the
lossless portable format while this matrix contains non-preserved outcomes.

## Regression coverage

- Workbook tests exercise real XLSX byte generation and parsing for values,
  formulas, core formatting, merges, dimensions, hidden axes, frozen panes,
  named ranges, tables, filter regions, print setup, and supported conditional
  formats.
- A pinned 19-file corpus checks independent semantic expectations across
  LibreOffice Calc, Microsoft Excel/Excel Online files from Apache POI, and a
  direct export of Google's official Sheets API sample workbook. Twelve
  fixtures pass import and eleven also pass msheet export/reimport. Eight fixture
  paths document concrete import or export gaps without being skipped.
- The first-party reader independently opens all 19 files and ratchets sheet,
  cell, frozen-pane, visibility, dimension, hidden-axis, border-edge, and
  defined-name, worksheet-filter, table, conditional-format, data-validation,
  hyperlink, legacy-note, and LibreOffice percentage print-scaling expectations
  with no expected failures in that supported slice. Conditional-format checks
  promote the Apache POI differential-style fixture and both LibreOffice color-
  scale worksheets. Table checks include LibreOffice standard and custom totals;
  the LibreOffice x14 fixture ratchets all four validation rules.
- The external interoperability lane validates passing msheet exports with
  Microsoft Open XML SDK 3.5.1, then opens/resaves them through LibreOffice and
  rechecks their normalized semantics. See `docs/xlsx-conformance-harness.md`.
- A separate first-party interoperability test validates a generated package
  containing styles, number formats, dates, dimensions, hidden axes, borders,
  workbook/local ranges, a formula-defined name, a dynamic-array spill, a
  worksheet filter, a table with a totals row, and conditional-format rules
  with Microsoft Open XML SDK and a LibreOffice
  open/resave cycle. The same gate round-trips a themed Excel corpus workbook
  and rechecks its resolved hyperlink color after SDK validation and
  LibreOffice resave. A dedicated generated workbook exercises standard numeric
  and cross-sheet x14 list validation through both external consumers. Another
  generated workbook preserves two legacy notes with distinct authors and
  multiline Unicode text, including a note on an otherwise empty cell, through
  SDK validation and LibreOffice resave. A dedicated print workbook preserves
  page setup, margins, scaling, print options, areas/titles, row/column breaks,
  and simple headers/footers through the same two consumers. A dedicated
  protection workbook preserves worksheet permissions, open editable ranges,
  unlocked cells, and hidden-formula styles through Microsoft SDK validation
  and LibreOffice resave. The generated seven-family chart workbook includes a
  styled line chart with markers, point styling, label formatting, chart/plot
  area styling, and detailed date/logarithmic primary axes; Microsoft SDK
  validates it and LibreOffice preserves its supported normalized semantics.
  The same workbook now covers vertical and horizontal categorical combos,
  same-type secondary series, a secondary scatter overlay, and dual-axis
  scatter groups with detailed secondary axes. Its generated chart parts also
  carry refreshed string/numeric caches, and the exact codec suite proves stale
  cache values cannot override formula-linked worksheet sources. The external
  chart workbook now includes theme-linked, system, and preset colors with tint
  and luminance transforms; the same chart exercises gradient and
  percentage-pattern fills. Microsoft SDK validates the color/fill graph and
  LibreOffice preserves the chart matrix on resave.
- A generated local-range PivotTable fixture is imported and exported again by
  the first-party codec, then validates workbook, worksheet, PivotTable,
  PivotCache-definition, and cache-record relationships with the Microsoft Open
  XML SDK. LibreOffice opens and resaves the first-party output, after which the
  reader reconstructs the shared durable PivotSource/PivotTable and the engine
  regenerates the report from worksheet cells. Focused tests cover range/table
  sources, report and axis filters, multiple measures, shared caches,
  deterministic archives, native date/numeric/manual grouping, advanced
  label/value/rank filters, grouped-field targeting, and value sorts,
  unsupported-semantic flattening, stale materialized output, and atomic
  rejection of mismatched relationships, filter/measure references, record
  counts, and discrete maps.
- Focused theme/style tests cover theme RGB/system colors, standard and custom
  indexed palettes, MRU custom-color import/export, positive and negative tint,
  linked-color warnings, base-XF inheritance, direct overrides, malformed
  references, invalid palette ordering, and duplicate/non-canonical export.
- Focused first-party tests cover shared-reference translation, legacy-array
  normalization, Office dynamic-array metadata, modern-function vocabulary,
  cached spill values, data-table flattening, workbook/local defined-name
  shadowing, formula names, relative-name handling, table/filter package graphs,
  calculated and total formulas, conditional-format/differential-style records,
  durable data-validation families, standard/x14 validation records, durable
  legacy notes, comments/VML relationship graphs, durable threaded comments,
  person/thread relationship graphs, replies, mentions and resolved state,
  malformed threaded-comment packages, durable print settings,
  local print names and worksheet print elements, worksheet/cell protection,
  editable ranges, verifier records, durable custom colors, and malformed formula/name/table/
  conditional-format/data-validation/comment/print/protection/chart families.
- Export tests assert SpreadsheetML font children remain in schema order. This
  guards a serializer defect first exposed by the independent Open XML gate.
- Session tests cover the asynchronous XLSX export facet.
- DOM tests cover download, atomic open, file identity, warning presentation,
  and malformed-file safety.
- Bun.WebView smoke coverage verifies the browser Blob/File round trip,
  lazy-loaded XLSX runtime, and workbook-semantics preservation in a real
  browser.
