# Workbook runtime

The workbook engine: immutable published workbook versions mutated only through
semantic commands that are prepared on detached state and published atomically.
It replaced the former mutable `@msheet/workbook` kernel (removed 2026-09-30; see
`docs/HISTORY.md` for why). The app, session and native/XLSX adapters all consume
this package.

`createWorkbookRuntime(options, onListenerError)` creates an empty workbook and
returns a frozen facade. The error reporter is required: observer failures are
reported after publication and cannot roll back an installed version.

## History-transparent presentation commits

Row-height refresh and `sheet.setZoom` publish history-transparent commits: they
advance the document revision for persistence without adding undo entries or
clearing redo. The runtime determines this marker from the command kind;
`sheet.setZoom` is rejected inside `workbook.batch`. Zoom retains the committed
evaluation seed and calculated results, and bypasses row-height measurement;
it publishes as an ordinary foreground command and must prepare synchronously.
Finite zoom inputs clamp and round to 10–400; non-numbers, NaN and Infinity
(including negative Infinity) are rejected with `invalidSheetCommand`.

Session restoration uses `restoreWithHistoryRefresh`: it carries the declared
`historyExemptSheetFields` (currently `zoom`) from the current version to sheets
present in both versions before optional row-height resolution. Only presentation
fields with no calculation or row-height effects, or effects on anything a
revision-pinned draft depends on, belong in that list. Restoration
publishes the adjusted target once and records `historyRefresh` for timeline
composition. Public `restore` retains its exact-history contract.

## Worksheet row defaults

Native worksheets may retain `defaultRowHeight` in pixels; absence resolves to
24px, including on new sheets. Snapshots publish the resolved value for session
and renderer consumers. Automatic sizing and header auto-fit add text growth
relative to the standard 13px font to that sheet default. Explicitly storing
24px preserves that authored field through native saves.

Deferred: inserted rows copying the height above, font-derived standard heights,
recomputing non-custom heights on load, column defaults, explicit custom-height
rows never auto-growing, and XLSX font points rendered as pixels. XLSX default
row-height parsing, mapping and diagnostics belong to slice A5b.

## Row and column formats

`rowFormats` and `columnFormats` retain sparse inclusive runs in worksheet
coordinates, independently of the finite grid. Runs never enlarge the grid.
Empty coverage omits the metadata key; native decoding rejects empty run arrays,
overlaps, unsorted runs, empty formats and adjacent identical formats. Native saves
preserve the canonical runs. Axis formats accept
ordinary editable fields except centre-across-selection and derived data bars or
icons. No per-cell records are generated for axis coverage.

Effective screen formatting uses whole-format precedence: an authored cell
format, then a row format, then a column format. A value, note or hyperlink
without an authored format falls through, as do spill children and generated
cells. Generated number formatting, table styling, conditional formatting and
workbook colors retain their existing composition. Session and renderer consume
the effective read model; sheet details do not expose the raw runs.

Whole-axis insertion inherits the axis run and every format-bearing cell record
immediately above/left of the insertion point (none at zero). Records, including
explicit defaults `{}`, are copied verbatim with empty literal content; content,
notes, hyperlinks and comments are not inherited. Subsequent runs shift and copies
clip at worksheet limits. Copying costs O(records in p−1 × count), with atomic
rejection when the materialization limit is exceeded. Borders, merges, CF/DV edge
extension, Insert Options and cell shifts (S5) are outside this inheritance rule.
Deletion trims coverage and coalesces adjacent equal survivors. The existing
structural command path, including table and session entire-row/column insertion,
owns this projection; duplicate-sheet preserves both catalogs.

A present cell format `{}` is explicit default and masks both axes. A row run
with format `{}` masks column formats in the same way; columns cannot contain
empty formats. Clear Formats and Clear All settle cells against post-command
axes and materialize `{}` only where the remaining axis base is non-empty. `cells.format` patches
the authored base; snapshot `authoredFormat` shares that base with effective
format reads, before table/conditional styling and color resolution.

Range copy, cut, fill/autofill, Paste Special Formats (also format painter), and
sort carry the source's effective R1 format and settle explicit defaults against
the destination axes. Blank transfers partition axis-run boundaries, skip equal
bases, and precharge differing rectangles before materialization. Sort carries
only stored records; blank cells' axis formats stay at their original rows.
Nonrepeating transfers bucket stored donors into the partition once using binary
search on its cuts; tiled fill lanes count their small source per rectangle.
Finite clipboard captures retain clipped, range-local axis context. Whole-row,
column and sheet COPY captures carry explicit axis intent, transferred runs and
full cross-axis context. Paste replaces destination lane runs, including source
gaps, then settles records and differing blank rectangles against POST axes.
Clearing and ownership use the union of source and destination grid extents;
format partitions span worksheet bounds. Grid growth covers the finite source grid
and any written partition records, never worksheet maxima merely for axis intent.
Columns paste only at row 0, rows at column 0, and sheets at (0,0). Protected
sheets refuse axis paste, and intersecting Pivot reports refuse geometrically.
Session tiles matching whole-axis selections in one undo entry and refuses
nonmatching multi-cell selection kinds for axis clipboards. Single-cell targets
retain the edge requirement. A finite range
spanning the grid still has finite semantics. Whole-axis cut uses the same sentinel
and destination format rules, removes source lane runs, and pastes once even into
multiple selected lanes. Same-sheet overlap removes PRE source ownership before
installing PRE captured runs. Vacated cells have no records and inherit remaining
axes. Protected source or destination sheets refuse axis moves; Insert Cut Cells
is disabled and explicitly refused. Structural axis movement remains deferred.
Whole-axis copy/cut carries size overrides and stored hidden flags on the transferred
axis (both axes for sheet captures). Captured maps use absolute worksheet coordinates.
Axis transfers copy sizes exactly as stored, without applying dimension input minimums.
Every destination lane receives the captured override or resets to default and visible;
whole-sheet paste also resets destination overrides beyond the source grid. Cut resets
vacated source lanes to default and visible, using PRE maps for overlaps. Finite
transfers are unchanged. Row captures carry automatic heights' baseSize (null means
no override), never the expanded measurement. Every written or reset row drops its
automatic-height entry, just like manual dimension writes.
Whole-axis outlines are captured at copy time as an id-less laminar family and
transfer lane depths and effective hiding (Excel-probed). Clipped identical
parent/child intervals merge with collapsed OR, losing redundant Excel depth.
Cuts clear vacated outlines. Matching PRE target intervals retain ids; changed
intervals allocate workbook-unique ids. Adjacent groups with different collapse
states stay separate brackets: a deliberate topology difference with the same
per-lane depth and hiding. Finite transfers carry no outlines. Portable/cross-window
clipboard documents carry the same absolute, id-less `axisOutlines` families,
including empty arrays; import validates range containment and strict laminar
nesting, and paste allocates destination ids through the same outline path.
Frozen panes, defaults (defaultRowHeight/default column width), and filter state
are not transferred.

Filter mode means at least one active criterion in a range or table filter,
including a criterion with an empty hidden-row snapshot. Its memoized runtime
read also governs [SUBTOTAL hidden-row semantics](../formula-pack-aggregates/README.md#subtotal-and-filter-mode),
including cross-sheet references and the inferred collapsed-group case from
Excel probes `resettle` s/t. Calculation visibility records include this mode,
so criteria-only changes recalculate visibility-dependent formulas.

COPY in filter mode takes visible cells only, including outside the filter range.
Manual hiding, filter hiding and collapsed outlines all exclude rows/columns.
One visible rectangle is an ordinary finite copy with relative formulas and rules;
multiple rectangles concatenate visible rows and columns in source order into a
finite rectangle. Formulas and spill children become `literal(value)` (exact typed
value, canonical input), the same conversion ordinary copy applies to generated
Pivot cells: numbers keep their exact captured value, dates keep their numeric
serial, and strings (including text that looks like a formula, boolean or number)
remain strings.
Number formats carry separately; formatted display text is never reparsed here.
Paste Special Values uses the same `literal(value)` conversion for formulas,
spill children, and all numeric/temporal literal sources. Only equal-valued text
and boolean literal sources retain their authored content. Its destination format
stays unchanged; ordinary paste still preserves authored sources. Stored numeric
input is the shortest round-trip string. Numeric editor text uses the
supplied authored format (including row/column inheritance): the selected temporal
section determines date/time kind, with a date upgraded to date-time when its
rounded whole-second time is nonzero. Times of a day or more also edit as
date-time, using the seconds-rounded serial's whole-day part. Regional input order
comes from `formatTemporalInput`, not the cell's display pattern. Negative serials and values
rounding to 2958466 or above keep localized canonical numeric text.
Elapsed formats use this same time policy: `0.5` under `[h]:mm:ss` edits as
`12:00:00 PM` in en-US, and `1.25` upgrades to `1/1/1900 6:00:00 AM`
using the Excel calendar. Day-zero editor text uses the reparsable pre-1900
extension spelling described below.
Unchanged single-cell F2 recommits
keep `[h]:mm:ss` and the serial, following TD-b1. Editing that date-time text
uses the DUR-b matrix: the built-in time family changes to `m/d/yy h:mm`, while
custom `[h]:mm` stays custom. Clock/elapsed autofill lanes share a time kind and
extend their arithmetic serials without an entry-source special case.
`inferNumberInputScaleFromDisplayFormat` reads the selected numeric section's core
parsed scale: exactly 100 produces localized canonical `value * 100` plus `%`,
rounded to 15 significant digits to remove multiplication noise (`0.07` → `7%`).
Repeated percent, comma-scaled percent, scientific, General and text (`@`) formats
keep canonical numeric text. Committing that text under `@` creates text.
Typed number and temporal sources use this same derivation whenever
`getCellDisplayFormat(authoredFormat)` is truthy, just as the grid does. This
includes inferred formats and explicit `General`. Entry uses the authored cell format
(or inherited row/column base), never conditional styling. Inferred formats are
sticky, with Excel built-in family replacement for typed dates, times and percent.
The format decides the kind: a typed date under `0.00` edits as its serial;
`1.50%` under its inferred `0.00%` edits as `1.5%`. Without a display format,
Automatic preserves source-based text (a typed date stays a date, `1.50` stays
`1.50`). Formulas and nonnumeric literals retain their existing editor text.
F2+Enter reparses through `commitEdit` → `cells.edit`, even when the text is
unchanged; it can change source metadata and creates history when content changes.
A typed date under `0.00` becomes a number source; a number under a date format
becomes temporal. Undo/redo restore the exact versions, including source and format.
Whole-second dates/date-times and times round trip, including imported date
sources with fractional days and imported time sources of a day or more.
Sub-second times render rounded to seconds and recommit at that precision
(`0.123456789` → `2:57:47 AM` → `0.12346064814814815` in en-US), as in Excel.
Percent parsing shifts the decimal exponent before conversion to a double,
avoiding division noise: `1.1%`, `56.7%` and `0.7%` store exactly the doubles
`0.011`, `0.567` and `0.007`. Inferred percent formats apply only when the
current display format is absent or `General`; existing auto and explicit formats
are retained (`1.50%` → F2+Enter keeps auto `0.00%` and display `1.50%`).
Non-finite number portions remain text (`±1e309%`), just as without `%`.
Finite extremes use canonical scientific source text rather than overflowing
fixed-point rounding; if percent multiplication overflows, source text falls
back to the canonical unscaled number. Other numbers with formats use localized
15-significant-digit text: imported `0.30000000000000004` under `0.00` edits as
`0.3` and recommits as `0.3`, consistent with Excel's 15-digit storage precision.
Consumers judge source-less literals by their typed value: numeric validation
accepts them like typed numbers. Find/Replace, the formula bar and editing use
format-aware editor text for both typed and source-less numbers.
Pivot output cells use their effective format (the pivot's number or date format
over the authored base) for editor and Find text. Replace never proposes a
replacement for a pivot output cell: Replace All changes the ordinary matches
only, while Find still matches pivot cells. Single Replace also skips locked
matches on protected sheets, using the write guard's cell/axis unlocks and open
editable ranges. A saved blocked target advances without writing; exhaustion
reports protection if any ordinary match is locked. Pivot ownership takes
precedence. `findReplaceTargets` returns the replaceable matches and whether
ordinary matches are protection-blocked, with the Find scan and classification
sharing one calculation budget. Replace All checks pivot ownership only, retains
locked matches and rejects the whole edit.
Pivot text appears in editor text and
Find without a quote prefix (`2024`, not `'2024`); editing pivot output is still
rejected. List validation and Text to Columns use that text only for source-less
numbers: a slash date stays one field with a comma delimiter; spaces split date-time text. Typed-write
list validation still compares source input; Text to Columns splits source input
for typed numbers (a typed date under `0.00` splits `1/2/2024`, while the formula
bar shows `45293`). Fill Series passes no format for source-less numbers and
keeps localized canonical numeric seed text; typed sources retain their seed
spelling and temporal stepping kind.
The synthetic range starts at the original selection's top-left. The in-process token exposes sorted
source row/column runs; session keeps the original finite bounds for the copy
overlay and uses the packed dimensions for TSV, paste selection and tiling.
The existing portable range document already carries this finite content and
formatting unchanged; source runs are not serialized.

Filter visibility is a snapshot taken when a filter command applies (Excel parity, "resettle"); sort, edits, recalculation and reload never re-hide rows.
Inside an active filter body, manual and filter-hidden rows are one hidden bit:
a manual unhide shows a filtered row, and full filter application, removal or dropping
that region clears manual hides throughout its body (Excel "resettle" probes Q1,
P6, M1–M5). Applying criteria then hides the rows they exclude. Headers and totals
are excluded from the body. Rows outside it keep their manual visibility.
The snapshot method `filterReapplyStatus` supplies availability for session’s `getWorkbookFilterReapplyReadModel`, which exposes Reapply; availability does not predict evaluation cost, so execution may still reject with `calculationLimit`.

`filter.reapply` fully evaluates one active range or table filter using its current
criteria and geometry, clears manual body hides, and replaces its snapshot.
It preserves criteria and sort metadata; inactive regions reject Reapply.
Adding criteria only on previously unfiltered columns of an active owner with
unchanged geometry is incremental (Excel "resettle" Q4 and P7). It checks only
the added criteria and unions failures with that owner's previous snapshot.
Identical, changed, narrowed or removed criteria, first criteria and geometry
changes fully re-evaluate and clear manual body hides. Incremental application
retains manual hides and skips rows hidden by its own snapshot, manual hides or
collapsed row groups. Other owners' snapshots do not exclude rows from evaluation:
each owner's incremental snapshot is independent.

`oneOf` may also store a non-empty `dateGroups` array. With groups present,
a date cell matches only through groups, never through exact `values` (probe 3,
probed in Excel). Non-date cells still match exact values, and blank inclusion is
unchanged. Without groups, exact values apply to all cells as usual. Each group
requires integer calendar
fields from year down to its `grouping` (year/month/day/hour/minute/second), with
no fields below it. Native saves preserve group records and their stored order.
Matching uses the shared display serial conversion, including serial 60 as
1900-02-29 and rounding the full serial to the nearest second (probed in Excel).
Only normalized serials at least 0 and below 2958466, with rounded years
1900–9999, match (probed in Excel). Serials 0 and 0.5 match year 1900 and
month 1900-01, but day 0 cannot match day-and-finer groups. Rounding can carry
0.99999537037 to day 1; negative serials never match. Serial 2958465.99999
matches year 9999; 2958466 does not (probed in Excel).
A date cell is the `date` or `date-time` kind of the authored format,
resolved by `getCellTemporalKind` (probe 3, probed in Excel); General numbers and
time-only or elapsed
formats do not match groups. The core matcher requires this classification as an
explicit input; runtime and session resolve the authored format, including row/column
inheritance, before classifying. Conditional formatting does not affect date
grouping; color criteria still use conditional formatting (probed in Excel).
The flat session menu retains a group criterion when its option selection is
unchanged, including when all options are selected. The menu keys
date/date-time options by their serial rounded to the whole second, with one option
per second. A changed subset encodes a day group when every date option of that
calendar day is selected, otherwise exact second groups for the selected options.
Identical groups are deduplicated in option order; non-date options remain values
and blanks remain `includeBlank`. If any selected date is ungroupable (negative,
at least 2958466, day 0, or rounding into year 10000), the entire selection falls
back to plain values without groups, preserving every source serial of merged
options. Selecting all options after a change clears it.
When no date option is selected, or an ungroupable date forces this fallback, the
menu emits a plain `oneOf` without groups: a date cell sharing a serial with a
selected non-date option stays visible (R1 limitation).
No date tree is provided.

Unrepresentable XLSX criteria retain manual hides under the
[adapter filter loss policy](../workbook-xlsx/README.md#xlsx-filter-loss-policy).
An XLSX round trip may move a manually hidden body row into the snapshot without
changing visibility. Collapsed outline groups remain separate: manual unhide
clears every filter snapshot containing the row, but a collapsed group still
hides it. This deliberately diverges from Excel's shared group/hidden bit.
Snapshot rows follow their records through structural edits, cell shifts and whole-row moves. Remove Duplicates
also moves surviving records' flags to their compacted rows and drops removed records' flags; this rule is
inferred, not probed against Excel.

Filter mode uses the same active-region predicate as snapshot evaluation:
at least one criterion column inside the region and a nonempty body, adjusted
for headers/totals. Table filters count only on this sheet with a filter and
`showHeaderRow !== false`. A criterion hiding nothing still enables this mode;
the derived union of filter snapshots is not the predicate. No active
criterion means ordinary copy, including hidden lanes and whole-axis intent.

Packed copies retain effective formatting (including inherited axis formats),
authored hyperlinks and border contributions owned by visible cells. At a packed
seam both adjacent owners retain their border contributions and source order.
Notes are dropped (Excel-probed); threaded comments are also dropped (unprobed).
Formula HYPERLINK results become plain literals. Whole-axis packed copies carry
no axis intent, heights, hidden flags or outlines; stored column widths are
re-indexed solely for Paste Special Column widths, not ordinary paste.
Packed copies carry data validation and range-owned conditional formatting:
visible coverage is packed and merged into rectangles within one rule, retaining
rule order and one statistical population. Formula binding programs retain their
historical bases and defer each visible row/column run's displacement until paste
composes it with the final displacement (also through portable captures), so
relative references keep their per-cell offsets in the destination (references
into hidden lanes are not remapped). Absolute references remain absolute; explicit
validation list ranges remain fixed source references, as in ordinary copy.
Rule-level anchors use the original anchor's visible image or the first packed
range's start. Condition text and slot keys stay unchanged until ordinary paste
projects the labels. The portable finite capture retains these programs.
Paste Special Formats carries CF only; Validation carries DV only, with ordinary
overlap retention. Single-rectangle and unfiltered copies keep rules as today.
**visible-cells copy, like every copy,
rejects merged sources (follow-up)**, checking the original bounds.

Unprobed defaults: all-hidden selections
reject with `No visible cells to copy.`; arbitrary multi-area selections retain
today's gaps and formulas. Areas exactly matching the bounding box's visible
blocks (Alt+;) use the same capture as plain copy. Format painter is unchanged,
and Pivot Cut-to-Copy fallback uses the user's original Cut mode and never packs.
Cut is unchanged: accepted moves carry hidden rows and formulas. Existing
worksheet-filter move guards require source and destination wholly inside the
same filter body and reject cross-sheet moves (Excel allows the cross-sheet cut).

Contiguous paste overwrites destination hidden rows. Whole-axis packed paste leaves data
below its finite extent (Excel clears to its own extent). Fill Down / Delete Row
visible-only behavior in filter mode remains a roadmap item outside this slice.

After paste the active cell resolves to a visible lane (a
deliberate difference: Excel leaves it on a hidden lane). A paste that would hide
every row or column rejects with lastVisibleAxisEntry, matching msheet's hide
command (a deliberate difference: Excel allows it; outline.setCollapsed currently
has no last-visible check, an inconsistency). When the resolved visible cell is
outside the paste selection, session selects that visible lane, as after Hide.
Paste Special Formats from one axis capture transfers the same axis runs,
widths/heights, authored hiding and rebuilt outlines as ordinary whole-axis paste,
plus cell formats, borders and conditional formats over the whole lanes. It keeps
content, validation, notes, hyperlinks and merges. Cell and border coverage uses
the union of source/destination grid extents; blank format partitions and
conditional-format coverage reach the worksheet edge. Values/Formula with no
operation and no skip blanks replace content over those union-grid lanes,
including hidden lanes, preserving other cell fields and all axis metadata.
Clearing visits stored cells, with per-cell budget and ownership/validation checks.
Exact lane-count multiples tile; non-multiples paste once, as ordinary axis copy.
Formats/Values/Formula require edge starts; Formats refuses protected worksheets.
Formats and column-width pastes retain the same last-visible-lane guard and
visible active-cell completion as ordinary axis paste.

Transpose remains finite dense transpose. Formats with skip blanks and
Values/Formula with skip blanks or arithmetic operations retain finite behavior.
Without transpose, validation and the skip-blanks/arithmetic carve-outs keep finite
per-tile semantics but use axis routing (selection edge, exact-multiple tiling and
rejection of non-matching whole selections).
Packed captures, validation and format painter also stay finite. Column widths
from columns/sheet captures copies exact widths and authored hidden flags once,
with a permissive start and no outlines; rows captures retain finite width-only
behavior (no row-height paste). Finite column-width captures ignore hidden columns
(unprobed). Formats does not carry merges, as before. Arithmetic operations still
materialize the grid-clipped source densely.
Insert Copied Cells with axis captures and multi-area axis transfers are unsupported.
Explicit format-only records still extend used range and default print regions;
axis catalogs alone do not. Cell shifts and remove-duplicates remain deferred to S5.

Input interpretation, protection and automatic row-height measurement consume the
authored axis base. Fill/autofill series parsing uses the destination's final
authored format after the effective source format has been transferred and settled.
Typing `=` in a text-format cell still enters session formula assist; that
session behavior has not been probed against Excel.
Clear Formats/All encode whole columns with rows `0..WHOLE_AXIS_END.row`, whole
rows with columns `0..WHOLE_AXIS_END.col`, and whole sheet with both (the core
constant names the worksheet maxima). Runtime recognizes only this sentinel;
session widens each selected whole-axis area independently. Whole-sheet clears
remove both catalogs; whole-column clears remove column coverage. A whole-row
clear writes `{}` over those rows iff column formats exist after the command;
otherwise it removes row coverage. Existing `{}` runs elsewhere are preserved.
Whole-column clears write `{}` wherever a cleared column crosses a non-empty
post-command row run, at any worksheet coordinate; the grid grows to cover them.
Whole-row and whole-sheet clears never write records. Tall row runs cost
O(run height) and may hit `calculationLimit`. XLSX imports explicit-default
custom-format rows as `{}` only
when column formats exist, and exports those runs using default XF 0 with
`customFormat="1"`. An orphan `{}` row run without column runs exports as `s="0" customFormat="1"` and re-imports without a run (semantically identical, no diagnostic).

## Protection

On protected sheets, copy/paste (including clipboard paste), cut destinations,
fill and autofill refuse locked destinations, even when the transfer would change
nothing. With `formatCells` permission, transfers carry the source's authored
format except `locked` and `hiddenFormula`, which stay destination-owned. Without
that permission, transfers carry content only and keep the destination's entire
R1 format, including number format. Inherited destination formats remain sparse.
A cut's vacated source keeps its protection so individually unlocked cells remain
editable.

Paste Special Formats (also used by format painter) requires `formatCells` and
can format locked destinations while keeping their protection. Without permission,
it rejects format targets, including unchanged targets; skipped blank donors
remain no-ops. Conditional-format rule transfers still reject on protected sheets.
Unprotected transfers continue carrying all source format fields, including
protection. Protected sorting keeps its existing behavior.

## Workbook color themes

The bounded model supports a complete twelve-slot workbook color palette and
ordinary cell font/fill/border links, including inherited font0. Authored colors
use `ColorSpec` from `@msheet/color`: concrete RGB or `{kind: "theme", slot,
tint?}`. Equal-looking RGB and theme references retain distinct raw identity.
`snapshot.cell` and range captures retain those raw specifications;
`snapshot.format` and `snapshot.resolvedBorders` return effective formats whose
colors are opaque `ResolvedColor` value objects resolved against that snapshot's
palette. Concrete-color and presentation boundaries unwrap them; resolved colors
are not authored specifications.

Native documents optionally retain a complete `colorTheme` and a raw
`defaultTextColor`. An absent palette uses Office 2013–2022; an absent text default
means concrete black. New documents explicitly link the text default to dk1.
Existing native RGB remains RGB, with no heuristic relinking, migration or older
native-format readers. Native saves preserve palette, default, raw links and raw
absence losslessly. XLSX retains genuine ordinary links with a complete source
palette, but has explicit losses for incomplete palettes, unresolved colors, external
partial-font materialization and chart defaults; see the
[adapter's color policy](../workbook-xlsx/README.md#workbook-color-links).

`workbook.setColorTheme` carries a complete palette and a captured expected
palette. Preparation compares normalized effective palette values (CAS), checks
every sheet's `formatCells` permission, and publishes through the ordinary
candidate path. Unrelated cell edits do not invalidate palette CAS. A successful
change creates one undo entry; equivalent palettes create none, and undo/redo
restores the exact version. Session's color-theme read model owns presets, slot
metadata, availability and the active color-filter warning, including compound
leaves on hidden/inactive sheets. Its editor captures the session lifetime and
palette; the app owns detached hex drafts, validation and preview. Cancel/Escape
discards the draft without publication or history. Autosave failure leaves the
successful edit committed and requires a reported failure with retry.

Print axis fill runs preserve sparse row/column backgrounds without expanding
blank cells. A blank cell with a conditional-format (CF) fill inside an axis run
prints the axis colour: this is a known CF print gap. A follow-up must provide a
bounded conditional-fill read path rather than adding dense per-cell evaluation
to axis runs. Axis formats do not change used-range or default print-area
discovery. Excel extends printed rows to styled rows (p5); pending owner question.
Session charges only kept fills after hidden/filtered rows and fill-less runs
are dropped. Runtime raw runs remain bounded separately at max(50,000, maxCells)
per sheet; exceeding either bound fails the whole preview.

Palette publication invalidates shared font/fill/border resolution for grid,
editor and print presentation. Grid and print share the border reader; table and
conditional styles retain their precedence. Concrete color filter snapshots remain fixed through palette changes. Palette changes do not
rewrite authored formulas or ordinary values, reevaluate volatile `RAND`, or
replay color sorts. Consumer boundaries are:

- CF rule/DXF colors and table/Pivot preset colors remain concrete.
- Charts and sheet tabs remain concrete; chart component defaults have the XLSX
  limitation linked above.
- Printing follows the same resolved cell font/fill/border colors as the grid.
- Color-filter/sort criteria remain concrete; filters match the resolved colors,
  while an existing sort is not reapplied on a palette change.
- MRU colors and number-format color directives remain concrete.

Implicit manual and evaluated-formula hyperlink fonts keep the existing concrete
blue `#0563c1` unless authored `textColor` overrides it.
The `hlink` and `folHlink` palette slots affect only explicit `ColorSpec`
references such as `{kind: "theme", slot: "hlink"}`; editing these slots does
not change the implicit style or author a text color. Excel named Hyperlink cell
styles and followed-link tracking remain separate work.

Transfers preserve raw authored links and resolve them against the destination
palette without replacing that palette. Range capture color context is separate
from document mutation policy. Cross-workbook copies compare source/destination
defaults by normalized `ColorSpec` identity, not rendered RGB. Different defaults
materialize the source default specification, including blank formatted cells;
equal specifications preserve inheritance. Implicit hyperlink presentation keeps
its separate concrete-blue policy.

Full Office theme fonts/effects, named styles, `.thmx`, dark mode, passwords and
performance work are outside this color-theme scope.

## Chart series

A chart without a `series` array has implicit series derived from its source, so
palette changes and source growth reach every series. As in Excel, a real series
edit (name, type, color, style, range) materializes explicit series as its side
effect; a session edit that leaves the series unchanged reports `unchanged` and
never materializes them.

Ordinary source-generated entries persist `sourceLine` as one contiguous range,
spanning the first to last real point on its sheet at authoring time. Identity
lines never use `areas`; the document decoder rejects that form. Projection and
move retire an entry whose line can no longer remain one range on one series-axis
coordinate. Only its sheet and series-axis coordinate identify the
series; category extents transport the reference through edits and never supply
data. Lines outside the current source remain dormant and resolve again when the
source expands over them. Sparse vectors ignore missing intersections and need
at least one real point. Repeated physical lines in an areas union resolve to the
first series in matrix order; duplicate authored coordinates are rejected even
when their category extents differ.

PivotCharts retain `sourceIndex` and semantic keys. Bubble charts and range
sources with `layout: "bubble"` also retain their existing ordinal behavior,
including content-dependent role inference. This is a known gap: bubble ordinals
are not structural-edit safe. Session type changes across this identity boundary
convert resolvable entries and drop unresolved entries.

Category styles (pie and doughnut slice colors) follow the same rule across the
other axis. On a chart with a cell source (range, table or name), Bubble
included, each entry persists a `sourceLine`: one
contiguous range on one category-axis coordinate. Array position carries no
meaning, and the decoder rejects positional entries, `areas`, and duplicate
coordinates. A category is identified only by its cells inside the chart source:
its label and its value in each represented series. Category overrides and
series values authored outside the source never decide it. One predicate
(`resolveChartCategoryStyles`) maps entries to categories for chart data, the
renderer, the session editor, table conversion and XLSX. The first authored entry
wins a category. Pie and Doughnut chart data also expose, per category, the
`sourceLine` a new style would persist. Structural edits, moves and sheet copies
transport lines like series lines. Deleting a category's own row or column
retires its style. A move that splits a line or overwrites its cells drops it. When
projection lands two lines on one coordinate, the first authored entry keeps it.
Lines left outside the source by a structural edit (for example, a table or name
shrink) stay dormant. A `chart.update` that changes the source keeps only lines
that still style a category of the new source; the runtime applies this rule, not
the session. Regrowing the range therefore does not revive dropped colors, and a
former category row that becomes the header row loses its color. An orientation
flip or a source reset clears all lines. PivotCharts, ordinary charts on a
PivotTable result, and sourceless charts keep positional styles, as Excel's data
points do. A Pivot refresh rewrites its output rows, so a line there has no
identity. Switching between a line-keyed source and one of these clears the
lines. Detaching the
source drops lines; table-to-range conversion converts resolved lines to
positional styles. Excel 16.114 behaves the same way: point colors follow
their category through row insertion, and a deleted category's color is
dropped.

## Loading and published state

`loadWorkbookRuntime(document, options, onListenerError)` validates unknown
format-neutral document data and reconstructs retained results before creating a
runtime. It returns either `{status: "loaded", runtime}` or a frozen rejection
without a runtime. Loading options contain host-owned formula packs,
calculation limits and an optional Pivot executor. The loaded runtime has fresh
local history and the same public methods as a blank runtime; it never mutates or replaces an existing runtime.

Worksheets support up to 1,048,576 rows and 16,384 columns, with zero-based cell
coordinates. Creation, loading and commands reject dimensions or cell writes
beyond those limits; rejected commands publish nothing. Formula references
beyond the limits return `#REF!` when evaluated, while an array crossing the
global row/column maximum returns `#SPILL!`. Smaller materialized grids may still grow up to
these limits. Whole-row and whole-column insertion grows the affected materialized
axis by the inserted count, even with a blank tail, capped at the worksheet hard
limit. Growth and structural projection prepare one candidate and one history
entry; original index and protection checks precede growth. Table whole-axis
insertion follows the same path. At the cap, authored-cell loss rejects atomically,
including blank cells with formatting, notes or hyperlinks; safe blank tails permit
insertion with the existing metadata clipping policy. Growth stays sparse and
raises the default-grid high-water mark. Undo restores exact original dimensions,
defaults and named caller bindings. Deletion keeps dimensions; insertion after the
final coordinate remains unsupported, and partial-cell shifts retain fixed bounds.

Whole-axis explicit A1 references use worksheet hard bounds independently of the
materialized grid, including historical named/generated programs, chart references
and internal hyperlink targets. Contained grid owners still use physical bounds.
Whole-column references (`A:A`, `'Sheet'!$B:C`) span every row: row insertion,
deletion and cell shifts never change them, while column splices, copy and fill
move their columns like other references; moving cells leaves them unchanged.
A read too large to make cell by cell within the limits stops below the last row
that can hold a value (authored or generated cells, and every spill seen by the
calculation). Every cell past it is blank: the rows are one shared frozen blank
row, charged to `maxMaterializedCells`, and the whole rectangle is the recorded
dependency and spill-staleness read. A missing worksheet reads as `#REF!` cells.
A whole column that is a direct operand of `+ - * / ^`, a comparison, unary
`+`/`-` or postfix `%` stays lazy (a range read directly by `&` or `@` stays eager): its rows past the extent are
one shared blank row, and an operator over such operands computes one shared tail
row instead of a million. The tail rows are charged to `maxMaterializedCells`
exactly as a dense array would be (`EvalContext.resources.reserveTail`) and are
exempt from `maxArrayCells`, so by default one formula holds about two whole-column
conditions (`SUMPRODUCT((A:A="a")*(C:C="b")*B:B)` computes, a third gives `#CALC!`).
`SUMPRODUCT` charges only the used rows of a plain reference argument. Anything
that needs the rows (`SUM`, spill placement, an `IF` lift) gets the dense array
once, and a million-row result still cannot spill (`=A:A*B:B` is `#CALC!`). Function
lifts such as `IF`, `LET` and names stay eager. Formula packs may skip the blank rows
only through `EvalContext.getRangeExtent`, `blankTailStart` or `uniformRows`, never
for correctness.

Whole rows (`1:1`, `$2:$5`) mirror whole columns: column splices and cell shifts
never change them; row splices, copy and fill move their rows. They read every
column densely, so a band wider than `maxArrayCells` (about 61 rows) is `#CALC!`.

Cutting whole columns or rows encoded by `WHOLE_AXIS_END` rewrites whole-axis
references as Excel 16 did in the whole-axis probes: a reference inside the cut
follows it, one wholly inside the overwritten destination becomes `#REF!`, and a
same-sheet endpoint inside the cut moves while the range stays ordered. Finite
ranges spanning the grid do not acquire axis intent. The move decodes the sentinel
once, uses the union of source and target grid extents for cell/rule ownership,
and gives worksheet-length reference geometry to cells, names, tables, rule
bindings, hyperlinks, charts and Pivot sources. Explicit references past the grid
are contained by that same geometry. Neither source geometry views nor worksheet
maxima grow the source grid; the destination grows to its union footprint and
written format partitions. Prepared bounds also own validation coverage, which
intersects validation rules before enumerating cells.

Internal point maps use the arithmetic keys from `@msheet/core/cell-address`:
row/column positions occupy 34 bits; adding a worksheet ordinal fits in an exact
53-bit JavaScript integer. A calculation's location codec retains only its input
worksheet catalog, supporting at most 524,288 sheets. Workbook keys belong to
that catalog scope and never enter documents, published state or history.
Per-sheet keys identify positions independently of the catalog. Neither key's
numeric ordering defines formula scheduling or spill priority. Existing string
keys used by document maps and adapters keep their contracts.

Ordinary calculation records value, input and occupancy dependencies in numeric
collectors, then seals bounded shared trace segments without expanded range
graphs. Previous traces and untouched neighboring cell slots are borrowed as
opaque handles. Equal ordered reads retain their trace and store roots;
metadata-only changes share range segments and preserve the reverse-index root.
Published dictionaries keep worksheet names/IDs rather than calculation-scoped
ordinals, including unresolved worksheet names. Logical dependency readers still
return owned records; exceptional spill-restart and frozen-cycle merging may
use that logical boundary. Dependency descriptors, sealed coordinate payloads
and transient calculation-state maps retain their existing layout.

Ordinary calculation inspects scalar result and spill fields without expanding
complete packed calculated records. A complete scalar-shape match against the
immutable base cancels the provisional result edit, retaining exact no-op roots.
Spill metadata, extra fields and explicit undefined fields require the full
comparison path. Evaluator scalar reads remain detached from stored values.

`prepareWorkbookLoad(document, options)` performs that same complete load but
returns an opaque, one-use preparation. `preparedWorkbookLoadDocument(prepared)`
exports canonical data for serialization without recalculation; the preparation
does not retain that expanded document. `loadPreparedWorkbookRuntime(prepared,
mechanics, onListenerError)` transfers the sealed state into a new runtime with
fresh history. Formula functions, arithmetic and limits stay those captured at
preparation; adoption supplies only execution mechanics. A consumed, fabricated
or serialized handle cannot load a runtime. Native opening uses this path to
avoid exporting and reconstructing the same state at each host boundary.

`preparedWorkbookLoadReader(prepared)` exposes the same canonical document as
reusable record iterables without constructing cell arrays. The reader pins one
sealed version, survives later adoption and edits, and retains no expanded-cell
cache. Acquiring it requires an unused preparation; iterating an acquired reader
does not consume that preparation. `validateWorkbookDocumentReader(input,
options)` performs the same complete semantic validation as document validation
before exposing this serialization capability. Record order follows the existing
canonical radix traversal, independently of packed numeric key order; it is not
numeric row-major order. Its `authoredPages(sheetId)` projection returns detached,
versioned data-only column/64-row pages, with canonical graph templates and
numeric/text channels. It copies packed channels without reading/capturing each
authored graph. Ordinary snapshot and worker document APIs still return owned
arrays; packing their already-materialized authored records is a separate
serialization cost. That path groups borrowed records and owns/captures at most
one 64-cell page at a time, without assembling a temporary runtime directory. Readers never expose private roots, mutable buffers or
identity caches.

`startLoadWorkbookRuntime(document, options, onListenerError)` is the cooperative
form: it returns `{result, cancel}`. The host `preparationScheduler` runs between
bounded steps, and `cancel()` settles `result` with a `loadCancelled` rejection;
a cancelled or rejected load never creates a runtime or publishes anything.

Calculation limits are per computation, not per document. Every cell formula
is evaluated in its own scope with the full limits in all three contexts (live
command, XLSX import, document load); a formula that exceeds one shows `#CALC!`
and nothing else is affected. A command never meters the total cost of its
formulas, so an edit is not refused because its formulas cost too much together.
A Pivot calculation and an effective-format read are likewise one computation
each with the full limits; one over its own limit refuses the command with
`calculationLimit`, as do the limits that span formulas (`maxDynamicDepth`, one
formula's static dependency ordering). Only the remaining non-formula work
(validation scans, structural table edits, remove-duplicates, write validation)
shares one cumulative command budget. What a formula is charged never depends on
cache warmth: shared lookups charge their construction on every use. Loading and export (`document()`, `documentAsync()`,
`validateWorkbookDocument`) are different: decoding, catalogs, ownership and
agreement checks, and encoding are file-proportional work bounded by the stored
byte size, so they are never charged against calculation limits.
`snapshot.serializationReadModel()` gives adapters the same policy for retained
content, rule formula bindings, static names and chart source definitions. It
does not evaluate formulas or effective formatting; worksheet bounds and explicit
caller/file caps still apply. The ordinary snapshot readers remain bounded.
A failure of the
command's own budget carries a `command` origin and is never converted to a
cell result. The scope is a root-orchestration capability
(`createComputationScopedBudget`, `createCommandBudget`, `createLoadBudget`);
features still receive only an ordinary `CalculationBudget`.

The core read and mutation methods are:

- `snapshot()` returns a retained immutable read of the current version. Repeated
  calls for that version return the same snapshot. Snapshots expose worksheet and
  workbook metadata, content reads, and effective formatting. Old snapshots remain
  valid after edits and history restoration.
- `execute(command)` captures command data immediately and queues semantic work.
  Results distinguish committed, unchanged and rejected commands. A committed
  result carries before/after snapshots and an opaque history handle. An unchanged
  result carries the existing snapshot. Semantic rejection publishes nothing;
  unexpected implementation failures reject the promise.
- `restore(history, direction)` performs exact undo or redo with a handle issued
  by this workbook. Foreign, copied, stale and invalid-direction requests reject.
  Restoration publishes a fresh revision without recalculating the saved values.
  Session owns the history timeline; workbook does not manage a UI undo stack.
- `subscribe(listener)` delivers committed snapshot pairs and returns an unsubscribe
  function. Observer-submitted commands run after publication. Subscribing the same
  function twice retains one subscription; either unsubscribe removes it.

Range cuts use the existing detached `range.move` preparation and one history
entry. Source-contained formula references follow the move before destination
references are invalidated. Overwritten destination-only single/whole-range
formula references become `#REF!`. A partial aggregate reference supports the
Excel-verified nonoverlapping same-sheet edge strip only when that strip's
translated coordinates fit wholly inside the remaining rectangle; the original
rectangle shrinks, without widening or introducing unions. Interior, outside,
reversed-partial, cross-sheet-partial, overlapping-partial and unproven dynamic
reference ranges are rejected. Direct named/chart/Pivot/hyperlink references
retain stricter source-partial and overwritten-destination rejection until their
specific reference rewrites are supported.

Worksheet-filter moves require both rectangles wholly inside the same filter
body. Coverage and criteria remain fixed; headers, totals, boundary crossings
and cross-sheet filter moves are rejected. Filter snapshots remain fixed across
cell moves. Tables, spills, merges, generated output
and protection retain their existing owner checks.

Snapshot `cell`/`cells` read authored and calculated/generated content. `format`/
`formats` compose authored, table and conditional presentation. Region content
reads omit absent cells; region format reads include every requested coordinate.
`cellLayoutFacts` sparsely projects stored authored, calculated (including spill
children), and generated records to frozen `{row, col, hasValue, align?}` facts in
row-major order. `hasValue` follows the same content-layer precedence as `cell`;
`align` comes only from the authored record. Generated-region blanks without a
record are omitted, while authored formatted blanks remain. It shares `cells`'
region-area limits without materializing public cell records. Generated-region
checks charge `maxDependencyEdges` per stored non-generated record, whereas
`cells()` checks and charges per coordinate (both skip these checks for generated
records). Thus `cellLayoutFacts` can succeed where `cells()` reaches that limit
on the same sparse range. Merge projection and effective conditional formatting
remain responsibilities of the caller.
Regions are inclusive, accept reversed bounds, and must be local to the supplied
sheet. Invalid sheet/coordinate requests throw `RangeError`; bounded evaluation
can throw the exported `CalculationLimitError`. Each read has an independent
budget, and region calls share temporary evaluation caches only within that call.

Explicit `cells.write` commands enforce data validation at the outer command
boundary. A batch checks each written coordinate once against its final values,
source lists and rules; intermediate invalid values do not reject a valid final
candidate. A surviving reject violation rejects the entire command with code
`dataValidation`. Warn and allow violations commit and return an owned `validation`
array on the outcome; warn does not pause the engine for UI confirmation. No-op
writes are checked too. Rule edits and unrelated recalculation do not retroactively
validate existing input. Feedback includes coordinates, rule ID, behavior and any
authored message/source error, and is never persisted or replayed by history.
Formula-defined list sources support single-cell and rectangular reference
results, including relative and nested names. Scalar, array and noncontiguous
results report an unresolved source; no name base cell is used as a substitute.

Snapshot `document()` exports an owned format-neutral `WorkbookDocument` for
future adapters. Cells are sparse logical coordinate records, with authored input
separate from retained formula/spill results. Manual Pivot source snapshots and
layouts are retained even when source cells have since changed. Export is bounded
and excludes storage topology, dependency indexes, history and allocator state.
This format-neutral document contract belongs to this package and is the one
full-document contract adapters can read and write.
The export can be loaded through the loading API; file-format conversion remains
the adapter's responsibility.

Native replay uses the format-neutral `WorkbookRecalculationInput` discriminator
`kind:"authored-recalculation"` through the same `prepareWorkbookLoad` transaction
and opaque, one-use adoption. Its authored document and validated replay inputs
retain per-formula evaluations, spill claims, authored filter snapshots, automatic
row heights and all Pivot captures/revisions, with no saved calculated values or
Pivot output. The existing calculation/spill/Pivot plans build runtime
metadata once. Reports explicitly mark `resultsCompared:false` and preserve resource,
semantics and dropped-claim diagnostics. Full `WorkbookDocument` loading still
recalculates and compares saved outputs strictly, including the differential oracle.
Only explicit replay preparation accepts authored page DTOs; full-document
validators retain their authored-array contract. The runtime validates complete
page structure before semantic interpretation, copies channels into owned private
storage, validates ordinary formula/literal/source fields using the same domain
checks as logical documents, and directly adopts eligible blocks. Rich graph
pages use the complete authored decoder and codec with at most 64 records live;
reference-backed pages below eight cells use ordinary records when JSON-safe.
Rare sparse records with admitted own undefined fields reuse graph wire and
return to reference storage after complete decoding, preserving property presence
without changing the runtime packing threshold.
Malformed descriptors reject rather than choosing a permissive fallback. The
existing persistent directory, copy-on-write editors and history remain the
owners after adoption. Page projection canonicalizes template/channel order
without expanding common graphs; formula evaluation replay remains record-based.

Native replay normalizes an explicitly cached blank literal to an absent cache;
authored content, public blank reads and subsequent edits keep their semantics.

Internal coordinate stores use persistent column directories and 64-row blocks
with two occupancy masks. Generic stores retain dense owned payload references;
semantic cell stores pack shared exact record shapes, numeric channels and text
channels in private block payloads. Blocks with fewer than eight occupied slots
retain owned references to avoid packing overhead. Document loading validates
common formula-only authored records and scalar saved results into private field captures, then writes those channels through
the same block codec without creating or recapturing logical cell wrappers.
Other records use the full logical decoder, including formatting, annotations,
literal source metadata and spills. Loading materializes only small reference
blocks; every shape uses the same semantic readers after sealing. Published
roots are frozen owned tokens whose directories are held privately by weak keys;
no mutable block draft escapes preparation. Generic payload identity is retained,
unchanged blocks and roots are reused, and closed editors retain their immutable
read state. Logical storage iteration is unspecified; document export preserves
its existing low-radix row-then-column order using a temporary index of occupied
blocks. Storage roots compare by identity, while rebuilt projections compare logical
coordinates and values. Detaching domain metadata preserves an encountered
immutable storage token instead of expanding or dropping its contents.

Packed semantic stores preserve field presence, array holes, aliases and exact
floating-point values, and reuse roots for identical owned graphs. Codec
equality also preserves key order and alias relationships; app-level guards
retain their spreadsheet no-op policy. Decoded
values held by a caller keep their identity through copies and edits via weak
references; the codec retains no expanded graph strongly. Private unexposed
projection drafts need only logical agreement with their packed reads. Editors
retain pending read identity even when first read after a block is sealed. Shape
and weak interning pools are bounded; no history backlink is attached to a value.
Capture first checks at most four recent exact templates; a mismatch uses the
full shape capturer. Matching preserves both directions of node identity, field
order and every parameter. Block drafts decode only slots retained at sealing.
Deletes record base presence first and resolve owned `before` data when an
effect consumer requests it; public effects remain plain immutable records.

Compiled formula programs use separate immutable tokens backed by exact packed
ASTs and parsed reference metadata. Template sharing follows the exact parsed
shape and bindings rather than grid contiguity: disconnected copied islands can
share a template while retaining distinct coordinates, spans and reference anchors.
Scalar arithmetic, comparisons, literals and cell references compile once per
parser-effective token layout under the command's captured function environment.
The bounded 128-entry preparation cache binds literal spelling and coordinates
through schema channels; positions, widths, qualification, anchors and reference
equality groups remain part of the layout. It retains no source ASTs. Other
syntax uses the ordinary parser and exact dependency walk.
Empty program stores use a compiler-owned block
builder that captures program parameters without per-cell tokens or edit records;
later edits retain the ordinary token/transfer path. Repeated preparation writes
replace their draft slot (for example, a table-header rewrite of a newly installed
formula). Sealing transfers draft parameters once; copying
a published token never links it to later blocks. Preparation pools are closed
in `finally`, and ordering reads references without decoding ASTs. Evaluation
executes eligible scalar templates directly from packed parameters with the
ordinary evaluator's coercion, lifting, numeric backend and per-node accounting.
Fallback evaluation uses an LRU of at most 128 expanded programs, cleared on
completion or cancellation.
A private document feed binds reconstruction to the exact sealed authored and
literal stores. Its formula classification masks and source fields supply compilation
and cleanup without logical authored replay; ordinary first-formula commands still
replay their effects. Direct-reference ordering reads indexable schema channels
only when names and structured references are empty. Complex references retain
complete eager resolver expansion inside the formula budget scope before any
direct-edge charges. Initial document scalar evaluation borrows a sealed program
block/slot synchronously, without temporary tokens or WeakRefs. Unsupported syntax
uses the bounded materializer; observed programs keep stable ordinary tokens.
Coordinate-only program scans do not manufacture roots.
Deferred cycle probes execute or materialize on invocation, and extensions still receive
fresh mutable ASTs. Uniform evaluation-stamp blocks share one owned reference;
mixed blocks preserve each stamp's identity. These representations do not change
per-formula charges, native documents, public snapshots or exact history.

Document reconstruction releases its feed on completion, rejection or cancellation.
Private reconstruction scans inspect scalar fields without populating
observed graph caches. The compiler's completed helper releases its closed editor
before evaluation. Once a calculation pass is stable, private finalization helpers
release consumed editors and read traces before the next projection pauses.
Dependency blocks use a dedicated reference-preserving codec. Logical readers
retain the complete dependency record contract and held observed identity;
unobserved effects decode fresh records without populating that identity cache.
Opaque trace descriptors and index pages are recognized by private weak registries,
compare by capability identity and survive detachment without marker expansion.

Actual ranges occupy exact-length segments of at most 256 entries, with four
Float64 bounds, lossless owner coordinates, local sheet dictionaries and read-kind
selectors. Initial projection flushes bounded batches across owners and sends the
same sealed capabilities directly to the reverse builder, without replaying
expanded traces. A stable live metadata pass also flushes at 256 changed owners
or 256 fresh reads before writing through the existing editors. Changed owners
share only new exact-length segments within that batch; a one-owner edit creates
only its actual read slots. Equal ranges and metadata-only changes retain old
spans, and no live draft crosses a command boundary. Descriptors retain only their own
spans and complete name/function/table/visibility metadata. Segments contain no
owner-descriptor, version, builder or other-segment back-links.

The reverse index is a persistent interval B+ tree rooted by target sheet name.
Leaves contain 128–256 locators through bounded local segment tables; branches
contain 32–64 children, except the root. Cooperative bulk sorting deduplicates
with the rectangle/owner/kind comparator and redistributes short final pages.
Private live editors copy affected paths and bounded siblings, share touched
paths within a batch and split, merge, redistribute or collapse roots as needed.
Changed trace segments retarget equal-key locators through the same copied path,
including branch fences; unchanged metadata and range content retain old spans.
Inclusive subtree bounds and leaf prefix maxima prune intersection queries;
queries walk comparator order and overlapping ranges can still visit many pages.
Value, input and occupancy reads remain distinct, including unresolved targets.
An empty index alone does not establish an initial projection: existing formulas
can have only name or function dependencies. Collection, sort and sealing staging
are released on completion, cancellation and failure, including unstarted
finalization generators. Old roots, traces and history remain immutable.

When the previous version has no formula programs, its literal result projection
is an immutable seed for private calculated block drafts. Format/annotation-only
records (empty literal) have no calculated result entry; clearing a value while
retaining its format or annotations deletes its previous result. Each calculation pass
gets independent drafts with read/overwrite/delete support and a shared 128-entry
decoded-read cache, rather than a per-cell effect map. Returned reads stay immutable;
their identity is private to preparation. Initial scalar evaluation shares the domain
validator with ordinary writes, captures validated fields directly, and returns
detached domain scalars without expanding calculated records. Generic records
retain the complete codec and its template/alias equality. Finalization revokes writes before yielding,
preserves unchanged seed blocks and releases staging on completion or cancellation.
Spill restarts retain only the first pass still needed for comparison. Workbooks
with previous formula programs retain ordinary result editors and exact history.
Saved-result agreement proves complete scalar object shapes through private field
readers, with unobserved complete logical comparison for spills, arrays, explicit
undefined fields and other graphs. That fallback retains alias-value equality.
The presence pass uses coordinate masks; saved records still charge first, followed
by all rebuilt coordinates, preserving resource precedence and row-major samples.

The public entry point does not export the implementation class, raw state,
storage editors, preparation functions, publication authority or generic mutable
contexts. Feature participants cannot import the package facade. The source-only
development class still provides inspection for internal tests.

Construction supports blank workbooks and validated documents. Format adapters,
the full command set and the app are integrated in production; the rewrite's
step-by-step log was removed from the tree (git history).

`runtime.submit(command)` returns a frozen ticket with `identity`, `result`, and
`cancel()`. Cancellation affects that submission only, including before it starts
or while its current computation is pending. It returns `true` when cancellation
is accepted and `false` after settlement or publication. A canceled result has
`status: "rejected"` and `code: "canceled"`; it creates no history entry. The ticket
continues to cancel the same command after internal re-preparation. To cancel all
currently pending commands, use `runtime.cancelPendingCommands()`.

### Live spill references

Postfix `#` resolves through a read-only formula host capability. Always read
and depend on the anchor before checking whether it is an authored formula;
then read its current projected extent through normal bounded range reads.
Formula anchors without a live multi-cell spill yield singleton references,
including errors and blocked spills. Blank/literal cells and spill children
are not anchors. Existing anchor dependency propagation, occupancy dependencies
and spill settlement retain recovery when the spill disappears or is obstructed.
No fixed rectangle or extra persisted spill metadata is stored for `#`.

Reference-result intent preserves IF branches, lazy LET bindings, LAMBDA calls
and formula-defined names through implementation-owned evaluator callbacks.
Ordinary scalar evaluation keeps its existing path; `#` uses AST fallback when
scalar compilation cannot represent it. Native reconstruction recomputes these
references, and XLSX converts the operator to/from `_xlfn.ANCHORARRAY`.

### Explicit implicit intersection

Prefix `@` evaluates its operand with reference intent. Contiguous references
select the caller's matching row/column and return a singleton reference; arrays
select top-left and return a value. Keep null in selected blank references so
reference consumers retain blank identity; calculation publication displays zero.
Selected presentation metadata follows the selected element. IF/LET/LAMBDA/name
reference hooks and the interpreter fallback are shared with `#`.

Reference intent separates bounds from evaluation-local deferred value readers.
Direct/qualified references, ranges, names, structured references, scalar IF
branches, LET and LAMBDA preserve that identity. `@` selects a singleton before
reading; ROW/ISREF inspect its geometry without materializing selected values. Reusable
LET bindings cache the reference, not an earlier selected projection. Ordinary
consumers materialize the full reference; arithmetic and actual array expressions
keep their full evaluation semantics. Existing fallback reference functions such
as INDEX/OFFSET still use their eager implementations; ROWS/COLUMNS also
materialize reference values despite using only their dimensions.
LAMBDA arguments that are computations still evaluate normally, including the
existing propagation of an unused argument's scalar error; this is not a general
lazy-argument redesign (Excel can ignore such unused errors).

Read dependencies and charges intentionally follow consumed values: a selected
reference reserves/reads one cell, not the whole rectangle. Name/table resolution,
branch conditions and spill-anchor eligibility/shape dependencies remain. A live
spill always evaluates its anchor before deferring footprint values; a full `#`
read charges the anchor plus the footprint, without a redundant operand read.
Failed materializations are not cached. Readers capture resolved sheet/bounds
and remain private to evaluation; projection publishes ordinary data. The final
AST result is materialized inside the active formula scope before cycle and
limit settlement, so selected self/mutual cycles still fail and resource failures
still become `#CALC!`. ROW/ISREF do not materialize reference values; identifying
a spill or computing a branch can still require cell reads.
Calculation semantics stamp 4 identifies these result and charge corrections in
native reconstruction reports; strict agreement still rejects stale results.

XLSX uses explicit `_xlfn.SINGLE`, protecting the entire imported prefix expression
when it is a colon or spill-reference operand. Excel resaves that elide `@` remain
a separate partial-import boundary; retained real Excel fixtures distinguish an
untouched resave from formulas edited in Excel.

Automatic text color for fixed filter/sort/menu criteria means inherited text or the same color specification as the stored default; a new-document hyperlink default is concrete blue. This follows the Excel 16.114 font-filter probe (inherited/theme1 versus equal-looking RGB). With no stored default only absent composed text is Automatic. Classification is derived separately from presentation provenance; a composed CF/table RGB equal to an RGB stored default also counts as Automatic.

### Whole-axis Format commands

`cells.formatRanges` accepts worksheet-space sentinel ranges: rows
`0..WHOLE_AXIS_END.row` mean whole columns, columns `0..WHOLE_AXIS_END.col`
mean whole rows, and both mean the whole sheet. Finite in-grid ranges retain
per-cell semantics; covering the grid does not imply an axis run.

Whole-column Format patches column runs and materialises intersections with row
runs. Whole-row Format uses Excel's saved scheme: for a row without an existing
row run, group the patched pre-column segments (including gaps) by format across
the entire worksheet width. The largest total width supplies the row format;
a tie chooses the group whose first segment begins at the lowest column.
Other segments become exception records. Existing row runs are patched uniformly.
Stored records retain their own merged formats; value-only records inherit the
pre-command axes. All record settlement uses the post-command axes.

Exceptions can occur at any worksheet coordinate and grow the finite grid to
cover their records. Axis runs alone never grow the grid.
A patch with `align: "centerAcrossSelection"` retains the existing in-grid
per-cell materialisation for whole axes, including the other fields in that patch.

### Print-area coverage

Print areas are plain `{start, end}` rectangles. Each axis must either fit the
current grid or span exactly `0..WHOLE_AXIS_END[axis]`, as derived by core's
`spansWholeAxis`; there is no stored marker. Partial edge-ending intervals remain
finite and grid-bounded. Native saves and history retain authored bounds exactly.
Structural edits pin a whole edited axis, while finite axes use grid projection.
Insert/delete cells leave an area whole on either axis unchanged.

Session derives printable regions at read time, never storing them. Whole axes
start at zero and end at the last print content within each area independently
(or zero when empty); finite axes print as authored. Print content unites
`usedRange(sheetId, within?)`, table ranges, pivot report ranges and object anchor
cells, intersecting each source with the area. Runtime used range includes sparse
cells, explicit cell formats, merges, border owners and finite CF/DV coverage;
row/column axis formats do not make cells used. The optional local window takes
worksheet-space corners in either order (0..WHOLE_AXIS_END); it is normalized and
intersected with the grid for used sources.

Follow-ups: print areas under cut/paste moves remain unchanged (finite or whole);
finite edge-ending areas such as `$A$5:$C$1048576` retain today's XLSX grid growth;
repeat titles already use axis ranges. Objects extend print content by anchor
cell only, not their visual bounds. Excel's column-header formatting can extend
whole-row print areas, whereas row-header formatting does not extend whole-column
areas; that column-format asymmetry remains a known gap.

### Conditional-format and validation coverage

Ordinary CF and DV coverage is a list of plain `{start, end}` worksheet-space
rectangles. Coordinates must fit `MAX_ROWS` / `MAX_COLS`, independently of the
current grid. Finite ranges beyond the grid are retained without growing it.
`spansWholeAxis` in core derives whole coverage from `0..MAX-1`; there is no
stored whole marker, and a range spanning only the current grid stays finite.

Structural projection uses a worksheet-sized axis. One shared interval
projection pins a whole interval on the edited axis under insert/delete,
including leading insertion. A surviving interval ending at the worksheet edge
keeps that endpoint, including a one-cell coverage tail. Reference projection
shares these pins but keeps single-cell formula references as points. Deleting
the entire orthogonal interval removes coverage. Cell-formula rewriting also
retains edge-ending ranges: deleting row 1 changes `=SUM(C11:C1048576)` to
`=SUM(C10:C1048576)` (Excel s4r3struct).
Formula programs union their binding partitions into logical rule coverage before
projecting pins once per rule. They project surviving callers, then copy the
adjacent surviving row/column's program into gaps between projected coverage and
surviving partitions, including leading inserted cells and pinned deletion tails.
Rectangle union, subtraction and displacement also operate in worksheet space
for clear, move, copy and fill; native
export/load and history retain this geometry exactly.
Sort leaves data validation, including checkboxes, on its cells (Excel parity, "dvl c").
Sort reorders only visible rows; filtered-out, manually hidden and collapsed rows keep their place and contents (Excel parity, "afsort"). Hidden columns move with their row.
Sort leaves conditional formats on their cells; they re-evaluate at their position (Excel parity, "cfsort"). Pivot-scoped rules follow their Pivot when the sort refreshes it.
Sort never validates the values it moves; a batch write is checked at its final
coordinate. Known batch-only gaps (no app path batches a sort): a sort whose
result is unchanged drops its row mapping, and a move drops a pending write whose
destination has no rule before a later sort carries it into one. Sort sees filter
snapshots, manual hides and collapsed groups changed earlier in the same batch.

The runtime intersects CF coverage with the sheet grid before preparing the CF
evaluator, retaining the original first area's top-left as an explicit formula
anchor when one was implicit. This boundary uses the grid, including empty
cells, rather than the content extent. CF and DV evaluator packages do not
interpret whole coverage. DV checks use worksheet coverage after grid growth;
special-cell results are grid-clipped, and visible-range reads remove hidden
rows for checkbox presentation. Whole rule rectangles contribute nothing to
used range; finite rectangles contribute only their intersection with the grid.

CF/DV formula bindings are semantically rebased after whole-axis structural edits.
A proven uniform run stores its formula at its range start, that start as its
anchor, the current sheet host, and no transforms. Candidate cuts come from the
shared structural partitioner; replay checks every other corner before rebasing.
Adjacent runs merge along the edited axis when forward translation agrees.
A rule drops its bindings only when every slot agrees with the projected label;
coverage before the formula anchor also requires reverse agreement to preserve
reference tombstones. This changes no stored type or native schema. Loading is a
faithful validator and never canonicalizes programs; native export/load and
undo/redo preserve their exact values.

Eligible histories contain only sheet/workbook/table/name renames or sheet
deletion before the new whole-axis step, optionally followed by its donor copy.
Name rename replay requires a function registry; without one the binding is
ineligible. Older coordinate programs, table-column and
conversion histories, and Pivot generated-reference regions keep exact replay.
Defined-name bindings are not canonicalized.

`serializationReadModel().ruleFormulaRuns({sheetId, ruleId, family, maxRuns})`
returns null for unbound rules, otherwise sorted, disjoint worksheet-space runs
whose union is the rule coverage. All formula slots share the overlay of their
binding rectangles. Each run's inputs translate from its start to every caller.
Transform-free off-start bindings split on both axes at formula translation-domain
edges before inputs are read at each piece's start. This preserves references
recoverable beyond a leading `#REF!` band. Exact programs and structured
references use finite one-cell runs; whole program coverage (including its
structural partitions) and whole structured-reference runs throw
`CalculationLimitError("maxCellReads")` before scanning. Exceeding `maxRuns`
throws `maxMaterializedCells`. Canonical bindings followed by one fill step use
the existing cut path; retained histories still require finite enumeration.
`resolveCalculationLimits` and `createCalculationBudget` let adapters meter their
own pure export computations with the same limits, without workbook mutation
authority. The serialization view is the sole rule-export reader; no per-cell instance
reader is published.

Move/cut uses source and overwritten-target endpoint cuts from the formula
rewriter on both axes, including strip-containment equality, mixed-absolute
orientation and worksheet-domain boundaries. Mixed-sheet ranges contribute both
endpoints without being rewritten as one rectangular reference. Eligible canonical or rename-only histories probe one cell per region
for safety, then verify all four corners before canonical rebasing. Relocated
proofs read the pre-move text-only prefix at its basis anchor, preserving endpoints
that would be invalid at a coverage edge, and use the move
step's worksheet geometry for whole-axis cuts. Retained and moved pieces of one
rule share the structural merger (rows, then columns); projected labels use the
same collapse guards. Unrelated moves therefore leave whole ordinary rules
unbound. Exact replay remains the fallback for unproven regions.

Cell shifts use the same two-dimensional endpoint regions as moves, with lane
and insertion-overflow/deletion boundaries supplied by `CellShift`. Host
partitions come from the shift projection; detached captured references have no
host displacement. Eligible lane programs, optionally followed by their donor
copy, are probed and rebased, then merged along rows and columns. Detached
partial-lane deletions still reject atomically. CF/DV references use worksheet
space in replay and validation: references beyond the materialized grid survive,
and insertion overflow at the worksheet edge becomes `#REF!`. Cell formulas and
defined-name insertion validation retain their grid semantics.

Insert Copied Cells (`range.paste` with an `insertCells` target placement)
is the only app route that shifts captured references before placement. Its
capture is finite even when the source rule covers a whole axis; axis captures
are rejected on this route. Ordinary detached clipboard captures keep their
snapshot references across later edits.

Ineligible whole histories (including generated regions, tables and earlier
unproven coordinate programs) still reject before enumeration. Proven constant
formulas retain endpoint-only preflight. Non-formula rules need none of these
enumerations. Pivot generated regions, table histories and whole
structured-reference run expansion remain deferred.

XLSX exports bound independent formula rules through these runs, grouping only
losslessly rebasable members. Native saves remain the lossless contract.

The session `workbook-conditional-format-editor` temporarily reuses an existing
rule's ranges in `parseRangeText` when the text is identical to that rule's
displayed `rangeText`. Delete this shim in slice c when session range parsing
and display support worksheet-space ranges directly.


## Excel 1900 calendar

See [core’s Excel 1900 calendar contract](../core/README.md#excel-1900-calendar).

Calendar fill steps by serial days and serial weekdays. Month steps clamp from
the origin on the Excel calendar; origin day 60 alone steps as March 0
(`buildDateSerial(1900, 3 + step, 0)`). Other origins gain no end-of-month
stickiness. Descending fill continues through 0 into negative serials.

Rich text runs belong inside authored literal content. They enter only through
native documents, XLSX-adapter documents and clipboard range documents; there is
no run-writing command. The cell read model derives `richText` only for the
literal layer. Native packed authored pages carry runs through the complete
content decoder. Run count is charged to `maxMaterializedCells`; run text length
is charged to `maxExpressionSteps`.

Command semantics (Excel X1, X4–X5, X7–X14):
- Whole-cell font patches remove the patched keys from all runs, including null
  deletions; other formatting leaves runs intact, including whole-axis commands.
- Unchanged literal text retains runs. Changed input (including formulas, empty
  editor commits and Clear Contents) drops runs and promotes the first run's font
  over the current cell format. Clear All removes content and formatting.
- Clear Formats drops run overrides and restores the default cell format.
- Paste Special Values/Formulas sources are plain. Values onto rich destinations
  retain unchanged text or promote the destination's first run for changed text.
  Ordinary copy/paste and fill-copy carry runs. Drag autofill copies text exactly,
  keeping its runs.
- Paste Formats promotes the source's first run before copying default text color.
  Fonted destination runs freeze only changed effective old font fields; fontless
  runs follow the new format. An absent old size means the default 13pt and is
  frozen explicitly as 13 when the new size differs. Default booleans are false;
  default text color is the workbook default (black when absent), except hyperlinks.
- Fill Series rewrites the final digit span in text, preserves prefix/suffix runs,
  and gives the entire rewritten number the font at its old first digit, mapping
  editor apostrophes onto values.
  Unrepresentable text results fall back to first-run promotion.

Known losses: `vertAlign` cannot promote (there is no cell-format field). An
absent default font family cannot be frozen, so such runs follow the new family.
Runs win over a table's forced bold (B9); converting a table to a range makes its
implicit cell formats permanent without stripping run overrides.
