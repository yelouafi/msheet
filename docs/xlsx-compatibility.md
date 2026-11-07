# XLSX Compatibility Contract

Updated: 2026-08-20

Status: standalone XLSX package plus workbook adapter in production

`msheet` treats `.xlsx` as a lossy interchange format. The workbook adapter
imports spreadsheet meaning that the application supports and exports a new,
deterministic OOXML package from the durable workbook state. It does not retain
the source archive, unknown parts, or unsupported XML for later replay.

Native `.msheet` files remain the lossless format for `msheet` semantics.
Legacy `.xls`, macro-enabled `.xlsm`, and binary `.xlsb` files are not accepted.

## User-visible contract

- Opening an XLSX never mutates the active workbook until parsing and
  validation have succeeded.
- Supported semantics become ordinary durable workbook state.
- Meaningful normalization, flattening, or omitted recognized content produces
  a structured compatibility warning.
- Export always creates a new XLSX from current workbook state. It is not a
  patch of the imported file and cannot preserve unsupported source content.
- The browser flow downloads a copy; it does not overwrite the original file.
- Users who need a lossless editable document should save a native `.msheet`
  copy before continuing work.

This deliberately avoids an opaque-preservation subsystem. Such a subsystem
would still be unable to promise faithful preservation after sheet renames,
range edits, object deletion, relationship rewrites, or recalculation, while
adding a second hidden document model and invalidation rules to every edit.

## Outcome vocabulary

- `preserved`: imported and exported as durable spreadsheet meaning.
- `approximated`: mapped to the closest supported representation and warned
  when the distinction matters.
- `flattened`: visible content is retained but richer semantics are removed.
- `unsupported`: not represented in the runtime model; recognized content is
  warned about and omitted.

## Baseline matrix

| Feature | Import | Export | Important boundary |
| --- | --- | --- | --- |
| Sheets, order, ordinary visibility, tab colors, gridlines | preserved | preserved | Very-hidden normalizes to hidden and warns. Theme/indexed/tinted tab colors resolve to concrete RGB and warn. |
| Text, numbers, booleans, dates, times | preserved | preserved | Dates use the workbook's 1900/1904 system and compatible formats. |
| Formulas and cached results | preserved | preserved | msheet recalculates; cached values are not authoritative. On open, per-sheet warnings count formulas whose recomputed results differ from the file caches; msheet keeps its own results. Non-classic error results (anything outside #NULL!, #DIV/0!, #VALUE!, #REF!, #NAME?, #NUM!, #N/A) export without a cached value or `t="e"`, without a warning; `fullCalcOnLoad` requests Excel recalculation. Classic error caches remain. Every cell formula is written as a dynamic-array formula. Conditional-format, validation, defined-name, chart-series and table calculated-column formulas are not marked. Explicit implicit intersection (`@`) exports as `_xlfn.SINGLE` and that reserved spelling imports as `@`, with reference semantics. Excel may elide leading `@` on external resave and rely on legacy implicit evaluation; import does not infer it for all legacy formulas, so those resaves remain partial. See the bounded scope in [known gaps](known-gaps.md#implicit-intersection-bounded-authoring-and-exchange). |
| Literal error values | preserved | flattened for non-classic errors | Classic errors retain `t="e"`. Errors outside the classic seven export as inline text with the same spelling; re-import produces text. One `unsupported-content` warning per affected sheet counts the converted cells and gives an address, for example: "2 cell(s) with error values Excel does not recognize were exported as text (for example E5)." Native saves retain error values. |
| Shared formulas | preserved | preserved | Imported as equivalent translated formulas; export need not retain OOXML sharing. |
| Legacy/dynamic arrays | approximated | preserved | Every exported cell formula carries dynamic-array metadata, with its spill extent or a one-cell reference, including blocked spills. Excel 2019 and older show braces on every formula. Legacy arrays normalize to the durable spill model and warn. Which of two colliding spills shows is not imported: the cells Excel's file shows are not read as claims, so the upper-left anchor wins (a documented loss; native saves keep the winner). |
| What-if data tables | flattened | unsupported | Visible cached values import; the data-table definition is omitted. |
| Core fonts, fills, alignment, wrapping, number formats | preserved | preserved | Built-ins 14 and 22 map to msheet’s Date (`m/d/yyyy`) and date-time short (`m/d/yyyy h:mm`) forms and export with those built-in IDs. An imported custom `m/d/yyyy` therefore re-exports as built-in 14, which non-US Excel displays as its own locale short date. Other custom date codes (including `m/d/yy` and `mm-dd-yy`) stay custom; conditional-format DXFs keep literal codes. Rich cell text and unsupported style details flatten or warn. |
| Theme/indexed/tinted colors | preserved / approximated | preserved / approximated | Complete 12-slot palettes and genuine ordinary font/fill/border theme references, including tints, are retained. Incomplete palettes are not retained; usable references source-resolve to concrete RGB, while unresolved references retain fallback diagnostics. Indexed colors and source theme/tint references in other current consumers (CF, tables/Pivots, charts, tabs, filter/sort criteria and MRU) resolve to concrete RGB with loss/unresolved diagnostics. Native saves retain the supported raw palette/default/specifications losslessly; XLSX partial-font materialization and chart defaults retain the [adapter's explicit loss boundaries](../packages/workbook-xlsx/README.md#workbook-color-links). |
| Row and column formats | approximated | approximated | Sparse column `style` and row `s` with `customFormat="1"` map to canonical axis runs without materialising cells. Whole-format precedence is cell format, row, then column. Axis borders and centerContinuous horizontal alignment are dropped with counted diagnostics; explicit-default value cells inside styled axes currently inherit the axis format (RC-S2 gap). Export partitions columns at all style/dimension boundaries and writes fall-through records with their R1 style. |
| Borders | approximated | approximated | Common line styles map; diagonal borders do not. |
| Merges, dimensions, hidden axes, outline groups, frozen panes | preserved | preserved | Row/column outline depth and collapsed state survive; depth beyond Excel's seven levels flattens and warns. Unit conversion can approximate widths/heights; split panes are unsupported. |
| Named ranges and defined names | preserved | preserved | External, generated, hidden, or unusual definitions may normalize or warn. |
| Tables and filter regions | preserved | preserved | Structure, formulas, totals, active value/text/number/date/color criteria, and value/color sorts survive. Dynamic, ranking, icon, grouped-calendar, and multi-column subsets normalize or warn. |
| Conditional formats | preserved | preserved | Supported rules/styles survive, including x14 negative and axis data-bar colors plus `3Arrows`, `3ArrowsGray`, `3TrafficLights1`, and `3TrafficLights2` icon sets with numeric, percent, percentile, or formula cutoffs. Formula-driven text and absolute-date comparisons normalize to equivalent expression rules and warn; custom icons, other icon-set families (including flags, symbols, and 4/5-icon sets), custom bar lengths, borders, gradients, directions, and axis positions do not. |
| Data validation | preserved | preserved | Standard/x14 numeric, list, date/time, length, and custom rules are supported; dynamic list formulas may flatten or be omitted. |
| Print settings | preserved | preserved | Practical page, margin, scaling, area/title, break, and simple header/footer settings survive. |
| Worksheet/cell protection metadata | preserved | preserved | Verifiers are compatibility metadata, not encryption; edit enforcement is outside this codec. |
| Hyperlinks | preserved | preserved | Cell URL/email and internal range/name links survive; drawing/object links warn and are omitted. |
| Legacy notes | preserved | preserved | Author/text survive; rich text and VML presentation normalize. |
| Threaded comments | preserved | preserved | Threads, people, replies, timestamps, resolved state, and mentions survive; live collaboration services do not. |
| Column, bar, line, area, pie, doughnut, scatter, bubble charts | approximated | approximated | Supported series, axes, styles, combos, secondary axes, anchors, and Bubble X/Y/size references survive. Bubble 3D, negative-bubble, custom-scale, and width-sized options normalize and warn; other unsupported families/styles warn or are skipped. |
| Embedded PNG/JPEG/GIF images | approximated | approximated | Payload and placement survive; crop, transforms, effects, linked media, and unsupported media normalize or are skipped. |
| Shapes, controls, background pictures | unsupported | unsupported | Recognized objects warn and are omitted. |
| PivotTables | approximated | approximated | Supported local range/table caches, reports, measures, filters, grouping, layouts, and sorts survive; unsupported semantics flatten to cells and warn. Custom measure number formats remain in materialized cells but export as General (`numFmtId="0"`) in the semantic Pivot definition, with a warning. |
| PivotCharts | approximated | approximated | Supported native PivotTable bindings survive; unsupported or flattened sources skip the chart and warn. |
| Slicers and timelines | unsupported | unsupported | Not represented in the durable workbook model. |
| Macros, external links, custom XML | unsupported | unsupported | Recognized content warns and is not retained. |
| Unknown OOXML parts/elements | unsupported | unsupported | No opaque round-trip promise exists. |

Comparison skips workbooks requesting full recalculation, manual-calculation workbooks, and external-workbook references. The reader's `external-links` warning also covers data connections, so these workbooks skip comparison too; this conservative over-skip is accepted. Missing caches, ISO date caches, and unsupported Excel errors are excluded per cell; a missing anchor cache does not exclude its spill children. The runtime volatile dependency closure is excluded. OFFSET/INDIRECT and their dependents are volatile too, so this exclusion under-reports differences. Numeric date caches use the workbook's date system and imported format to normalize to the runtime epoch; ordinary numbers and time-only fractions remain unchanged. Numeric comparisons use 1e-9 relative tolerance and snap both magnitudes below 1e-12 to zero. Spill comparisons count each formula once across the union of saved and recomputed extents. The diagnostic appears only when opening XLSX; reopening a native autosave does not repeat it.

## Sheet views

The per-sheet `showZeros` option is preserved through XLSX import/export and
native saves (absent means true). When false, numeric zero has empty display and
clipboard plain text unless the section its effective number format selects for
zero is the format's third (zero) section; conditional sections such as `[=0]`
that select an earlier section still hide the zero. Grid, print and text
measurements share this rule. Hidden zeros retain content and block neighboring text overflow. Values,
formulas, edit text and TEXT() results are unchanged.

Filter labels, format preview, slicers, timeline, charts, status bar and Show
Formulas mode are unchanged. A UI toggle is outside this slice.

## Public API and ownership

`@msheet/xlsx` is the application-independent XLSX library:

```ts
const decoded = await readXlsx(bytes);          // XlsxWorkbook
const bytes = await writeXlsx(decoded.workbook);
```

`@msheet/workbook-xlsx` owns the msheet semantic bridge:

```ts
const imported = await parseXlsxWorkbook(bytes);
const exported = await serializeXlsxWorkbook(document);
```

The bridge returns structured warnings and implements the generic
`@msheet/workbook-io` adapter contract. `apps/msheet` registers that adapter and
owns browser file effects; session and workbook do not reference XLSX.
`@msheet/ooxml` owns ZIP, XML, content types, and relationship mechanics,
`@msheet/xlsx` owns SpreadsheetML records and package I/O, and
`@msheet/workbook-xlsx` owns msheet compatibility policy.

`@msheet/xlsx` depends only on `@msheet/ooxml`. Address/name validation,
shared-formula translation, colors, threaded-comment identifiers, print
records, and protection records are XLSX-owned and do not import
`@msheet/core` or `@msheet/formula-language`. Conversion to the corresponding
msheet domain types happens only in `@msheet/workbook-xlsx`.

## Safety limits

Import rejects malformed packages, missing worksheets, unsafe paths,
inconsistent relationships, hostile XML, archives over 50 MiB compressed or
250 MiB expanded, archives with more than 10,000 entries, and semantic
expansions beyond their documented bounds. Expanded array ranges, hyperlink
ranges, notes, and concrete names share a 100,000-cell ceiling. Print,
protection, drawing, comment, and PivotTable structures have additional local
limits.

Failures are atomic and use `XlsxWorkbookFormatError`; compatibility loss uses
`XlsxCompatibilityWarning`. After open and download, the app reports the
warning count and keeps an expandable, sheet-qualified detail list available
until dismissal instead of presenting XLSX as lossless.

## Row and column format policy

The standalone codec retains axis XF indices, including zero and style-only
records. Row `s` is ignored unless `customFormat="1"` is enabled. Styled empty
rows are written with both attributes. The adapter maps each source record once
through the ordinary cell-XF mapping and canonical core run builder. Style-only
axes never enlarge the finite grid. Excel never writes style-only `<col>`
records: its width-bearing columns still expand widths per column and grow the
finite grid, retaining the existing dimension cost. The generated style-only
fixture isolates the style-storage cost. Materialised intersections (for example,
Excel's C5 after applying row blue then column yellow) stay authored cell records;
file-time resolution does not reconstruct command-time field merging.

`unsupported-cell-style` diagnostics prefixed **Axis formats** count source
`<col>` elements or styled `<row>` elements once per category, irrespective of
range width. Borders are dropped; centerContinuous drops the unsupported
horizontal alignment while retaining other supported alignment fields. A style
left empty after these losses creates no run. Source records are sorted and overlapping column styles are clipped at
boundaries in O(k log k); later source records win, including mapped-default
styles that clear earlier coverage. One diagnostic counts later source records
that overlap any earlier record, once each. Only fields visible through the
existing style mapping can receive axis-specific diagnostics; unsupported XML
already discarded by the standalone style reader retains its existing warnings,
without inventing per-axis provenance. Export reuses the cell mapping's loss
categories (including clip text and automatic number formats) with the same axis
prefix and a count of emitted source records. Separate axis fonts follow the
ordinary-cell color policy: absent/automatic colors import as explicit black
when the workbook has a text default; export copies the raw workbook text default
into separate fonts that lack a text color. Both approximations warn with counts.

Value cells whose mapped format is undefined (including nonzero default-equivalent
XFs, `s="0"` and absent `s`) inside a retained axis format receive a separate
counted diagnostic. Enabled row styles mapping to nothing also receive a counted
diagnostic when they cross styled columns. Empty explicit-default `<c/>` records
are dropped by the standalone reader and remain uncounted. Excel displays their default formatting; msheet
currently falls through to the axis until RC-S2 supplies explicit-default
markers. Empty explicit-default records and `row s="0"` crossings likewise show
the axis format until S2. This is a known display loss, not lossless external resaving.

Default-valued axis formats export a distinct explicit default XF (zero indent)
when the cell mapping would otherwise return style zero, preserving whole-format
coverage and unfilled intersections. Existing unsupported-format export losses
remain counted. Fall-through manual hyperlink fonts use the existing colorless
policy. Inherited formula-link fonts use the theme `hlink` color with a diagnostic:
without a hyperlink element, a colorless separate font would reopen as automatic
black. Formula destinations remain computed, never authored hyperlink elements.

Export writes authored records without a format using R1 (row before column),
including note/link records and border-only materialisations. It partitions
columns at width, hidden, outline, collapsed and style boundaries and coalesces
adjacent equal segments. A D width plus D:XFD style therefore emits D with width
and style, followed by E:XFD with style. Import/export style storage is bounded
by runs and records, never covered column coordinates. SpreadsheetML cannot
range-encode rows: export must emit one record per styled row. Existing sparse
per-index dimension/outline mappings retain their separate representation costs.
Pivot output inside styled areas currently exports unfilled; this remains a known
gap in Pivot materialisation, separate from ordinary authored records.

## Regression coverage

- The standalone XLSX suite owns format parsing/writing, malformed package
  behavior, deterministic output, and the broad vendor corpus. The workbook
  adapter suite owns only `XlsxWorkbook`/`WorkbookDocument` mapping and its
  intentional approximation or loss diagnostics.
- A SHA-256-pinned 19-file corpus from LibreOffice, Apache POI's Excel files,
  and Google's Sheets sample passes all declared direct `readXlsx`
  expectations. All 19 also pass direct `writeXlsx`/`readXlsx` round trips
  without a known corpus gap.
- The detailed corpus lane pins hyperlink/note content, formula and name
  normalization, native date-system/style records, tables, validation,
  conditional formats, print scaling, and other feature-specific semantics.
- The external lane validates standalone `writeXlsx` output with Microsoft Open
  XML SDK, then opens/resaves it with LibreOffice and rechecks it through
  `readXlsx`. Exact LibreOffice-only ratchets cover x14 validation reduction,
  equivalent date-format rewriting, and hidden-column width normalization. A
  second composed lane retains adapter-generated feature coverage.
- App DOM and Bun.WebView tests cover download, atomic open, expandable
  warning details, browser Blob/File handling, outlines, active filters/sorts,
  and real-browser round trips.

See [XLSX Conformance Harness](./xlsx-conformance-harness.md) for commands and
fixture policy.
