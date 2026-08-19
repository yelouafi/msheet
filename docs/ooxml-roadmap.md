# OOXML I/O Roadmap

Updated: 2026-08-19

Status: Core XLSX milestone operational; Milestone 5 has ordinary range-chart read/write

## North Star

`msheet` should own a small, headless, loss-aware OOXML package layer that
turns workbook meaning into portable `.xlsx` files without making ExcelJS or
another spreadsheet object model the source of truth.

The layer should make the common path dependable:

```text
PersistedState
  -> workbook-owned XLSX semantic adapter
  -> @msheet/ooxml parts, relationships, and XML
  -> safe .xlsx package

.xlsx package
  -> @msheet/ooxml package reader
  -> workbook-owned XLSX semantic adapter
  -> PersistedState + structured compatibility warnings
```

This is not a plan to recreate every Excel feature. It is a plan to own the
transport and the supported semantic surface that `msheet` can test, explain,
and evolve.

## Product outcome

The finished system should provide:

- A first-party OOXML package layer with deterministic, testable behavior.
- Explicit preservation, approximation, flattening, and unsupported outcomes.
- Safe handling of malformed archives, oversized expansions, hostile XML, and
  invalid relationship targets.
- A path for preserving unknown OOXML parts without placing them in the
  durable workbook model.
- Full control over the XLSX features that `msheet` owns: cells, formulas,
  styles, merges, tables, filters, names, conditional formats, print setup,
  data validation, hyperlinks, comments, drawings, charts, and PivotTables.
- A compatibility matrix backed by real fixtures instead of library claims.

The native `.msheet` format remains the lossless application format. XLSX is a
portable interchange format with explicit compatibility boundaries.

## Package boundary

Create a new headless package:

```text
@msheet/ooxml
  XML tokenization, escaping, and writing
  ZIP/package abstraction
  OOXML parts and relationship graph
  [Content_Types].xml registry
  opaque-part preservation
  archive/XML safety limits

@msheet/workbook
  XLSX semantic import/export adapter
  PersistedState mapping
  workbook warnings and compatibility policy
```

`@msheet/ooxml` must not depend on `@msheet/workbook`, `@msheet/session`,
React, the DOM, browser APIs, or Zustand. It should not know what a cell,
table, chart, or formula means.

The workbook package remains the owner of persistence semantics. The new
package owns the reusable transport and OOXML mechanics below that adapter.

### Initial API shape

Keep the public surface deliberately small. Names may change during the
spike, but the boundary should look approximately like this:

```ts
interface OoxmlPackage {
  parts: ReadonlyMap<string, Uint8Array>;
}

interface OoxmlLimits {
  maxCompressedBytes?: number;
  maxUncompressedBytes?: number;
  maxEntries?: number;
  maxPartBytes?: number;
}

readOoxmlArchive(
  input: ArrayBuffer | Uint8Array,
  limits?: OoxmlLimits,
): Promise<OoxmlPackage>;

writeOoxmlArchive(pkg: OoxmlPackage): Promise<Uint8Array>;
```

Relationship and content-type models now extend this archive contract through
the schema-neutral OPC graph API.

The ZIP implementation should sit behind an internal archive interface. The
first implementation may use JSZip so that OOXML work can start immediately;
removing that dependency is a later decision, not a prerequisite for proving
the package boundary.

## Existing leverage in the monorepo

The repository already owns most of the semantic work needed by an XLSX
adapter:

- Cell/range addresses: `packages/core/src/cell-address.ts`.
- Numbers and spreadsheet date/time conversion:
  `packages/core/src/numeric.ts` and `packages/core/src/temporal.ts`.
- Cell formats, borders, merges, named ranges, tables, and worksheet filters:
  the corresponding modules under `packages/core/src/`.
- Chart types, source descriptors, normalization, and style models:
  `packages/core/src/charts.ts` and `packages/charts/`.
- Conditional-format rule types, normalization, and evaluation:
  `packages/conditional-formatting/`.
- Print settings and header/footer models:
  `packages/workbook/src/print-settings.ts`.
- Range/table/named-range/PivotTable chart data resolution:
  `packages/workbook/src/chart-data-resolver.ts` and
  `packages/workbook/src/pivot/`.
- Structured compatibility warnings and archive preflight patterns:
  `packages/workbook/src/xlsx-workbook.ts`.

The current adapter's domain mapping should be extracted and rewritten against
neutral OOXML records rather than copied with ExcelJS types attached.

## Remaining low-level infrastructure

Before first-party package work, the monorepo did not contain reusable XML or
OPC infrastructure. `@msheet/ooxml` now provides archive preflight, secure XML
tokenization and writing, content-type registration, relationship resolution,
and whole-package graph validation. Remaining low-level work includes:

- Opaque graph-edit orchestration and relationship rebasing when parts move.
- Optional first-party deflate/inflate, CRC verification, ZIP64, and data
  descriptor support if replacing JSZip becomes worthwhile.

These are the high-risk parts of the project. They are not hidden inside the
existing workbook utilities and should be treated as first-class milestones.

## Guiding decisions

1. The workbook model remains the source of truth. OOXML records are an import
   and export representation, never durable application state.
2. Keep semantic mapping above `@msheet/ooxml`; keep XML/ZIP mechanics below it.
3. Preserve unknown parts in an import envelope or round-trip package, not in
   `PersistedState`.
4. Use structured compatibility warnings for semantic loss. Fail closed for
   malformed or unsafe packages.
5. Do not use regular expressions as the general XML parser. Regex may remain
   in narrowly bounded diagnostics or fixture assertions only.
6. Produce deterministic output where OOXML permits it: stable part ordering,
   relationship identifiers, and generated metadata.
7. Keep the current ExcelJS codec available as a compatibility oracle until
   the first-party codec passes the same fixtures.
8. Do not make “remove every third-party dependency” a milestone by itself.
   The ZIP backend can remain replaceable and independently evaluated.

## Milestones

### Milestone 0: Contract and fixture inventory

Progress as of 2026-08-18:

- A pinned 19-workbook corpus spanning LibreOffice Calc, Microsoft Excel/Excel
  Online, and Google Sheets now exercises normalized import expectations with
  exact known-gap ratchets.
- Passing fixtures are exported and checked by Microsoft Open XML SDK 3.5.1
  plus a LibreOffice headless open/resave cycle.
- Fixture digests, source revision, upstream assertions, and license provenance
  are recorded in-repo. See `docs/xlsx-conformance-harness.md`.
- `@msheet/ooxml` now has package metadata, public archive contracts,
  deterministic read/write behavior, and package-boundary enforcement.
- Deeper Excel/Google feature fixtures and workbook semantic codecs remain
  open.

Deliverables:

- Scaffold `packages/ooxml` with package metadata, TypeScript build, exports,
  and package-boundary coverage.
- Define the `OoxmlPackage`, archive, relationship, content-type, warning, and
  safety-limit contracts.
- Split the XLSX compatibility matrix into preserved, approximated,
  flattened, unsupported, and opaque-preserved outcomes.
- Inventory representative fixtures from Excel, LibreOffice, Google Sheets,
  and msheet-generated files.
- Record licensing and attribution requirements for any code studied or
  adapted from ExcelJS, Hucre, ZIP libraries, or XML libraries.

Exit criteria:

- The low-level package has no workbook dependency.
- The fixture matrix names the expected semantic outcome for every feature in
  the current 2B baseline.
- The replacement seam can run the existing ExcelJS codec unchanged.

### Milestone 1: OOXML package transport

Slice 1 and Slice 3 progress as of 2026-08-18:

- Added a workbook-independent `@msheet/ooxml` package and in-memory byte-part
  store.
- Kept JSZip behind the archive API with no backend types in the public
  contract.
- Added central-directory preflight for size and entry limits, unsafe and
  case-folded duplicate names, encryption, unsupported compression, ZIP64,
  and multi-disk archives.
- Added deterministic part ordering, fixed ZIP timestamps, typed failures,
  caller-byte isolation, and adversarial package tests.
- ZIP64 is deliberately rejected in the current archive backend.
- Added strict `[Content_Types].xml` parsing/writing, immutable registration,
  override-first lookup, and complete per-part content-type validation.
- Added relationship-part/source naming, strict relationship parsing/writing,
  deterministic first-free `rId` allocation, internal/external targets, and
  safe relative-path plus fragment resolution.
- Added whole-package graph validation for orphan relationship parts, duplicate
  IDs, unsafe or dangling targets, stale graph metadata, invalid package
  metadata targets, and missing content types.
- The permanent package suite validates the complete graph of all 19 pinned
  XLSX fixtures and ratchets the current inventory of 162 relationships.
- Untouched known and unknown part bytes remain unchanged while the graph is
  inspected. Opaque graph-edit orchestration remains a later cutover concern.

Deliverables:

- Implement an archive reader/writer interface.
- Add ZIP preflight for compressed size, expanded size, entry count, duplicate
  names, path traversal, and unsupported/encrypted entries.
- Implement an in-memory part store with stable part names.
- Implement relationship parsing, target resolution, and relationship ID
  generation.
- Implement `[Content_Types].xml` registration and validation.
- Preserve untouched parts byte-for-byte when the round-trip path allows it.

Initial implementation note:

- JSZip may back the archive interface during this milestone. The OOXML
  package must not expose JSZip types, so a later archive implementation can
  replace it without changing workbook code.

Exit criteria:

- A valid workbook can be opened, enumerated, copied, and written without
  changing unrelated parts.
- Malformed and oversized archives fail before workbook replacement.
- Package tests cover relationship and content-type graph changes.

### Milestone 2: Secure XML foundation

Slice 2 progress as of 2026-08-18:

- Added a pull-style XML tokenizer with QName and namespace resolution,
  balanced empty-element tokens, attributes, comments, CDATA, and processing
  instructions.
- Added fatal UTF-8/UTF-16 decoding, XML 1.0 character/reference validation,
  line/column errors, and explicit byte, depth, attribute, and token limits.
- DTDs and markup declarations are rejected; custom and external entities are
  never resolved.
- Added a deterministic XML writer with namespace management, stable attribute
  ordering, typed errors, and safe text/attribute escaping.
- The permanent package test now tokenizes all 223 XML and relationship parts
  across the pinned 19-workbook corpus.
- Unknown XML parts remain byte-opaque. Only schema-aware codecs may regenerate
  a part; tokenization alone is never used as a lossy preservation mechanism.

Deliverables:

- Add a streaming or pull-style XML tokenizer with namespace/QName support.
- Add safe text/attribute escaping and deterministic XML writing.
- Reject or ignore DTDs, external entities, invalid encodings, and excessive
  nesting according to explicit limits.
- Define unknown-element behavior: preserve raw subtrees where safe, otherwise
  retain the containing part as opaque.
- Add fixture tests for Excel namespaces, extension lists, rich text, and
  escaped formulas/strings.

Exit criteria:

- XML parsing is usable in Node, Bun, and the browser without DOM assumptions.
- The parser never expands external entities or unbounded recursive content.
- Round-tripping an untouched XML part does not silently remove extension
  namespaces or unknown attributes.

### Milestone 3: Core XLSX read/write

First vertical-slice progress as of 2026-08-19:

- Added workbook-owned neutral records for workbook calculation/date metadata,
  worksheet structure, cells, formula metadata, cached values, and merges.
- Added explicit `parseXlsxWorkbookFirstParty` and
  `serializeXlsxWorkbookFirstParty` APIs. The existing ExcelJS-backed APIs
  remain unchanged and continue to serve the app plus differential tests.
- The reader resolves workbook and worksheet parts through the OPC graph and
  imports sheet order/name/visibility, gridline state, frozen panes, merges,
  shared strings, inline/rich text flattening, numbers, booleans, errors,
  ISO dates, and formulas with cached values. Shared formula groups are
  translated into equivalent per-cell formulas; legacy arrays and metadata-
  backed dynamic arrays map to spill anchors and cached spill children.
- The writer produces deterministic minimal SpreadsheetML packages with shared
  strings and recalculation metadata. Dynamic arrays include the workbook
  metadata part and modern-function compatibility prefixes expected by Office.
  Generated output passes Microsoft Open XML SDK validation and a LibreOffice
  open/resave round trip.
- Data-table formulas are intentionally flattened to their cached values with
  a structured warning because msheet has no durable what-if table model.
- Formula-family validation rejects missing shared anchors, invalid or
  overlapping array ranges, nested formula anchors, and projected array input
  exceeding the 100,000-cell safety limit.
- Added a schema-aware `styles.xml` codec for number formats, direct-RGB font
  and solid-fill colors, font attributes, alignment, and common cell borders.
  Patterned fills, rotation, shrink-to-fit, diagonal borders, and exotic style
  variants remain explicit approximations.
- Added `theme1.xml` color-scheme parsing for RGB and system colors, legacy and
  custom indexed palettes, SpreadsheetML HLS tint/shade resolution, and
  `cellXfs` inheritance from `cellStyleXfs`. Theme/indexed links flatten to
  concrete RGB because workbook state owns appearance rather than an OOXML
  theme graph.
- Added row heights, column widths, hidden axes, and style-only cells. Unit
  conversion is intentionally approximate and reported through the existing
  compatibility warning.
- Number formats now drive temporal interpretation with correct 1900/1904 date
  system normalization. This closed the final core exception in the pinned
  1904-date fixture.
- The first-party reader opens all 19 pinned XLSX fixtures. Its expanded core
  ratchet now covers cells, panes, visibility, dimensions, hidden axes, and
  border edges with no expected failures. The Milestone 4 ratchet now also
  covers workbook/local and formula-defined names.
- The external gate now exercises styles, dates, dimensions, hidden axes,
  borders, workbook/local and formula-defined names, and a dynamic `SEQUENCE`
  spill, worksheet filter, and table with a totals row while passing Microsoft
  Open XML SDK validation and a LibreOffice open/resave semantic check. A
  themed Excel 2007 corpus workbook also survives
  first-party import/export, SDK validation, and LibreOffice resave with its
  resolved hyperlink color and named ranges intact.
- The core Milestone 3 formula, style, dimension, and date-system slices and
  Milestone 4 everyday workbook-semantics interchange are complete within the
  documented compatibility boundary. Milestone 5 drawings, charts, and
  PivotTables are the next OOXML target.

Implement the semantic surface already covered by Slice 2B.1:

- workbook and worksheet names/order/visibility;
- cells, shared strings, inline strings, booleans, numbers, dates, errors;
- formulas, array/shared/dynamic formula metadata, and cached values;
- styles, number formats, fills, fonts, alignment, borders, and merges;
- row/column dimensions, hidden axes, and frozen panes;
- workbook calculation settings and date system.

Exit criteria:

- Import/export matches the current compatibility matrix.
- ExcelJS remains a differential oracle for values and supported semantics.
- Real Excel and LibreOffice reopen the generated fixtures without repair
  dialogs.
- Browser and Bun WebView tests cover lazy loading and file round trips.

### Milestone 4: Everyday workbook semantics

Progress as of 2026-08-19:

- Added workbook-owned defined-name records and deterministic
  `<definedNames>` read/write in the workbook part.
- Workbook and worksheet scope, same-name local shadowing, absolute rectangular
  ranges, formula/constant/multi-area expressions, and comments map to the
  existing durable named-range model.
- The LibreOffice named-range fixture now ratchets four workbook ranges, two
  formula names, and four local names. The broader ExcelJS corpus path also
  closed its `Global1`-style name gap by validating A1 ambiguity against the
  actual XFD/1,048,576 grid bounds.
- Generated/orphaned or reserved `_xl*` names remain explicit warning cases.
  Hidden-name visibility and special procedure/publishing metadata flatten;
  non-A1 formula base contexts warn.
- Microsoft Open XML SDK validation and LibreOffice open/resave now exercise
  workbook/local ranges and a formula-defined name in the external gate.
- Added workbook-owned records for worksheet filter ranges and tables without
  leaking SpreadsheetML relationship ids or part names into durable state.
- The reader resolves worksheet `tablePart` relationships and imports table
  ids/names, bounds, headers, totals, columns, calculated-column formulas,
  standard/custom totals, filter affordances, and table style flags.
- The writer emits deterministic table definition parts, worksheet relationship
  parts, content-type overrides, `tableParts`, and worksheet `autoFilter`
  elements. Active worksheet/table filter criteria and sort state deliberately
  flatten to current row visibility with a structured warning.
- LibreOffice table fixtures now ratchet standard and custom totals in the
  first-party corpus lane. Focused malformed-part tests cover relationship ids,
  child counts, column metadata, and active-predicate warnings.
- Microsoft Open XML SDK validation and LibreOffice open/resave now also cover
  a table totals row and standalone filter range in the external gate.
- Added workbook-owned conditional-format rule records plus workbook-level
  differential-style records corresponding to SpreadsheetML `cfRule` and
  `dxfId` links.
- The reader and writer now preserve cell-value and formula rules, literal text
  variants, blank/error, duplicate/unique, ranked and average rules, relative
  dates, two/three-color scales, basic data bars, priorities, stop-if-true, and
  supported differential font/fill/alignment/number-format fields.
- Icon sets, absolute date comparisons, exact/formula-based text operands,
  PivotTable scope, conditional-format borders in durable state, and x14 data-
  bar axis/negative-color options remain explicit warning boundaries.
- The first-party corpus ratchet now includes Apache POI conditional formatting
  and LibreOffice color-scale expectations. Focused tests cover all supported
  rule families, malformed priorities/ranges/dxf links/counts, deterministic
  output, and unsupported icon-set warnings.
- Microsoft Open XML SDK validation and LibreOffice open/resave now exercise a
  differential-style cell-value rule and a three-color scale in the external
  gate.
- Added workbook-owned data-validation records and direct standard
  SpreadsheetML plus Office 2010 x14 reader/writer support. Durable list,
  boolean, whole-number, decimal, date, time, text-length, and custom-formula
  rules map without OOXML-shaped state leaking into the workbook model.
- Literal, same/cross-sheet range, and named-range list sources, multiple target
  ranges, formula operands/anchors, blank handling, messages, and
  allow/warn/reject behavior round-trip. Narrow static `INDIRECT` list sources
  flatten to their currently resolved named range with a warning; arbitrary dynamic
  list formulas remain outside the durable model.
- The LibreOffice x14 validation fixture now ratchets all four rules. Focused
  tests cover both dialects, every durable validation family, malformed ranges,
  counts and formula shapes, checkbox approximation, and LibreOffice's unused
  `formula2` output.
- Microsoft Open XML SDK validation and LibreOffice open/resave now exercise a
  generated standard numeric rule and a cross-sheet x14 list rule.
- Added workbook-owned cell hyperlink metadata plus neutral worksheet hyperlink
  records. The direct reader/writer preserves relationship-backed external
  targets and location-backed worksheet ranges or named ranges, including
  tooltip and display metadata without conflating them with cell content.
- Range hyperlink targets participate in structural row/column edits and named-
  range targets follow renames. Multi-cell OOXML source ranges expand under a
  bounded 100,000-cell limit; drawing hyperlinks and unsupported location
  expressions remain structured warning boundaries.
- The Apache POI cell-link fixture now ratchets its external target. Focused
  malformed tests cover invalid references, missing relationships, and
  overlapping source ranges. A dedicated generated hyperlink workbook passes
  Microsoft Open XML SDK validation and a LibreOffice open/resave semantic
  check for external, worksheet-range, and named-range links.
- Added workbook-owned legacy cell-note metadata and neutral worksheet note
  records. The direct reader/writer preserves single-author plain text through
  SpreadsheetML comments parts and their worksheet/VML relationship graph;
  rich-text and VML presentation details are explicit normalization warnings.
- Native persistence and structural row/column edits retain or move notes with
  their owning cells. Session commands, note indicators, and collaboration
  services remain outside this codec slice.
- The Apache POI various-data fixture now ratchets its two original authors and
  exact multiline note text. Focused malformed tests cover author ids,
  worksheet relationships, rich-text normalization, and invalid exports. A
  dedicated generated notes workbook passes Microsoft Open XML SDK validation
  and a LibreOffice open/resave semantic check, including a note on an otherwise
  empty cell.
- Added codec-neutral worksheet print records by reusing the workbook-owned
  durable model. The direct reader/writer maps print options, preset/custom
  paper and margins, actual/percentage/fit scaling, simple headers/footers, and
  manual row/column breaks without introducing SpreadsheetML-shaped state.
- Multiple print areas and repeating rows/columns round-trip through local
  `_xlnm.Print_Area` and `_xlnm.Print_Titles` definitions. Focused tests cover
  malformed elements, invalid ranges/breaks, unsupported expressions, and
  conflicting duplicate built-ins. Identical built-in duplicates are accepted
  because LibreOffice emits reordered duplicate print-title unions on resave.
- The LibreOffice page-scale fixture now ratchets first-party percentage
  scaling. A dedicated generated print workbook passes Microsoft Open XML SDK
  validation and a LibreOffice open/resave semantic check for page setup,
  margins, fit scaling, print options, areas/titles, both break axes, and simple
  headers/footers.
- Added package-neutral worksheet protection policies with positive operation
  permissions plus durable cell locked/hidden-formula style flags. The direct
  reader/writer inverts SpreadsheetML lock flags only at the codec boundary and
  preserves legacy/modern password verifiers as compatibility metadata.
- Passwordless and verifier-backed multi-area editable ranges round-trip through
  `protectedRanges`. Identity security descriptors warn and are dropped because
  msheet has no identity service; protection remains edit-safety rather than
  encryption, and workbook edits are not yet policy-enforced.
- Focused tests cover OOXML schema defaults, malformed booleans/references,
  incomplete verifiers, duplicate range names, native persistence, and
  structural edits. A dedicated generated protection workbook passes Microsoft
  Open XML SDK validation and a LibreOffice open/resave semantic check for
  permissions, editable ranges, unlocked cells, and hidden formulas.
- Added direct `styleSheet/colors/mruColors` interchange for the existing
  normalized, ordered 18-color workbook palette. Direct RGB values preserve
  exactly; theme/indexed/tinted entries resolve to concrete RGB at the codec
  boundary and warn rather than leaking OOXML theme linkage into workbook state.
- Focused tests cover durable round trips, schema ordering, linked-color
  flattening, empty/duplicate/mixed-source records, palette normalization, and
  strict core-writer validation. The generated external workbook now includes
  MRU colors and passes Microsoft Open XML SDK validation; LibreOffice accepts
  the file but removes this UI-history metadata when it resaves it.
- Added a separate durable threaded-comment model instead of coercing Office
  comments into legacy notes. It preserves participants, root/reply hierarchy,
  timestamps, resolved state, plain text, and mention ranges; native
  persistence and structural row/column edits retain the complete thread with
  its owning cell.
- The direct reader/writer now owns Office 2019 person and threaded-comment
  parts, content types, and workbook/worksheet relationships. Focused tests
  cover malformed GUIDs, missing participants and parts, invalid parents and
  mention ranges, extension warnings, core and durable round trips, and global
  identifier uniqueness. Microsoft Open XML SDK validates the generated
  package. LibreOffice accepts and resaves it but strips the thread metadata.

Named ranges, tables, filter regions, conditional formats, data validation, and
cell hyperlinks, legacy single-author notes, and practical print settings are
complete for the documented first-party boundary. Worksheet protection
metadata and direct interchange, the workbook custom-color palette, and
threaded-comment interchange are now complete for this milestone boundary.
Command-level protection enforcement and collaborative comment authoring
services remain in later product/session milestones.

Add the features currently mapped by Slice 2B.2a:

- [x] workbook and worksheet named ranges;
- [x] tables, table styles, totals, and filter regions;
- [x] worksheet/table filter criteria with explicit unsupported outcomes;
- [x] conditional formats, including supported relative-date rules;
- [x] data validation;
- [x] hyperlinks;
- [x] legacy single-author notes/comments;
- [x] practical print setup, print areas, titles, breaks, and headers/footers;
- [x] worksheet/cell protection metadata and editable ranges;
- [x] custom colors where the model allows;
- [x] threaded comments.

Each feature must reuse the existing core/session/workbook models rather than
introducing OOXML-shaped state into the runtime.

Exit criteria:

- `docs/xlsx-compatibility.md` is updated for every newly supported field.
- Every supported feature has package-level fixtures and workbook tests.
- Unsupported subsets produce structured warnings or remain opaque.

### Milestone 5: Drawings, charts, and PivotTables

Progress (2026-08-19): the drawing-package foundation, the first four
ordinary-chart slices, and the first semantic PivotTable import/export slice are operational. Worksheet drawing relationships, chart relationships,
one-cell/two-cell/absolute anchor import, deterministic one-cell anchor export,
and all seven durable base chart families now round-trip. Range and explicit
series references, titles, legends, axis visibility, major gridlines, basic
data labels, blank/hidden-data flags, names, and z-order map to durable chart
objects. Direct-RGB chart/plot/series/point fills and lines, transparency,
width/dash, markers, styled titles/legends/data labels, label formats, and
detailed primary/secondary category/date/value axes now map as well. Multiple
OOXML chart groups preserve per-series chart types, primary/secondary axis
assignment, and global series order for vertical column/line/area combinations,
same-type secondary series, horizontal bar/line combinations, secondary scatter
overlays, and dual-axis scatter charts. Generated output
includes formula-linked string and numeric cache snapshots for chart titles,
series names, categories, and values. Cache points are regenerated from current
worksheet cells on every export; imported cache structures are validated but
never become the durable chart source. Theme-linked, system, and preset solid
chart colors resolve to concrete RGB. DrawingML tint, shade,
luminance-modulation, and luminance-offset transforms apply in document order
before normalization. Gradient fills normalize to their
midpoint color with interpolated transparency; percentage patterns normalize
through deterministic foreground/background blending. Generated output
passes Microsoft Open XML SDK validation and a LibreOffice open/resave semantic
check. The reader now discovers worksheet PivotTable parts and workbook
PivotCache definitions, validates their relationship graph and optional cache
records, maps supported local range/table reports to the durable PivotTable
model, and regenerates results from current worksheet cells instead of trusting
cached output. The writer now emits deterministic local range/table caches,
cache records, materialized report cells, and definitions for the same everyday
subset. Native `fieldGroup` metadata now round-trips supported year, quarter,
month, and day hierarchies, numeric intervals, and manual item groups. Reports
share one package cache when both their durable source and grouping signature
match; incompatible report-owned groupings receive separate caches.
Standard PivotTable `filters` metadata now round-trips the durable label,
measure-value, and top/bottom item-count filter families, including filters on
generated grouping fields. Measure-based axis ordering uses validated
`autoSortScope` references and collapses back to the durable source field on
import. Native PivotChart `pivotSource` metadata now binds chart parts back to
their worksheet PivotTable by name, while regenerated series formulas remain a
non-authoritative display snapshot. Import resolves that identity to the
durable `pivotTableResult` source and ignores stale formula overrides.
Microsoft Open XML SDK and LibreOffice open/resave coverage pin the full
first-party round trip; LibreOffice's current removal of PivotCharts while
retaining their PivotTables is recorded explicitly. Embedded PNG, JPEG, and
GIF worksheet pictures now map through DrawingML picture frames and media
relationships to a durable base64 image sheet object. Their payload, name,
title/alternative description, z-order, and normalized anchor survive the
first-party round trip, render in the grid and print preview, pass Microsoft
Open XML SDK validation, and survive a LibreOffice resave. Native durable
gradient/pattern definitions, editable shape/control semantics, advanced PivotTable
cache semantics, and non-drawing opaque preservation remain open. Fully
unsupported worksheet drawing layers now retain their recursive chart,
relationship, and media subgraph byte-for-byte in a transient first-party
round-trip envelope. This includes shape-only layers, unsupported chart
families, linked images, and unsupported embedded media formats. The envelope
deliberately stays outside `PersistedState`; callers opt in by passing it back
to export. Omitting it drops the opaque drawing, while adding a semantic
chart/image to the same sheet invalidates that layer with a structured warning.
Mixed semantic/unsupported drawing parts remain open.

Implement OOXML drawings and relationships first, then add semantic objects:

- [x] drawing relationships and sheet-object anchors for charts and embedded
  PNG/JPEG/GIF pictures;
- [x] ordinary range chart read/write for the seven current base types;
- [x] chart titles, legends, axis visibility, major gridlines, basic data
  labels, and series references;
- [x] direct-RGB chart fills, lines, markers, text styles, data-label formats,
  and detailed primary axes;
- [x] theme-linked, system, and preset solid chart colors with tint, shade,
  luminance-modulation, and luminance-offset transforms;
- [x] deterministic gradient and pattern chart-fill normalization to the
  existing durable solid-color model;
- native durable gradient and pattern chart styling;
- [x] supported combo charts and primary/secondary axes using the existing
  per-series chart model;
- [x] formula-linked chart string/numeric caches with explicit stale-cache
  regeneration and formulas retained as the durable source;
- [x] semantic import/export of local range/table PivotTable definitions and
  deterministic shared caches, with cache records and materialized cells
  regenerated from worksheet data rather than treated as authoritative;
- [x] native date, numeric, and manual PivotCache field grouping for the durable
  grouping subset;
- [x] label, measure-value, top/bottom item-count filters, and label/value axis
  sorts, including supported generated grouping fields;
- [x] native PivotChart source identity and generated display-series references
  for supported semantic PivotTables;
- calculated/OLAP caches, unsupported advanced filter families, and custom
  semantic number formats;
- advanced PivotCache refresh/version lifecycle behavior.

Do not flatten charts into cell data. Do not treat a chart's cached values as
the durable chart source.

Exit criteria:

- Existing chart and PivotTable roadmap fixtures survive import/export.
- Ordinary, combo, secondary-axis, and PivotChart cases have separate tests.
- Unsupported chart families remain opaque on round-trip instead of being
  silently converted to a different chart.

### Milestone 6: Opaque preservation and codec cutover

Progress (2026-08-19): opaque preservation now covers fully unsupported
worksheet drawing layers. Exact tests pin byte identity for shapes, unsupported
radar charts, linked images, unsupported embedded media, drawing/chart parts,
their `.rels`, and reachable payloads while still allowing ordinary cell edits.
Mixed line/radar coverage proves any successfully imported semantic object
keeps the whole layer out of the envelope. Tests also pin explicit opt-out,
forged-envelope rejection, and semantic chart/image invalidation. Microsoft
Open XML SDK validates the generated shape and radar packages; LibreOffice
open/resave output can be captured into a new envelope and preserved again.

Deliverables:

- [x] Preserve shape-only worksheet drawing parts and their recursive
  relationship/media subgraph when the user edits unrelated workbook data.
- [x] Preserve fully unsupported chart/image drawing layers, including their
  recursive chart/media dependencies, when no semantic object was imported.
- [x] Invalidate a preserved drawing layer when a semantic chart/image is
  authored on the same worksheet.
- Preserve macros, themes, external links, slicers, timelines, custom XML,
  and mixed semantic/unsupported drawing parts.
- Define invalidation rules for each additional opaque family when a known
  relationship or source range changes.
- Add a dual-codec test harness comparing ExcelJS and first-party output.
- Switch workbook persistence to the first-party codec for the passing feature
  set.
- Keep ExcelJS behind a development-only or fallback adapter until release
  confidence is established.

Cutover gate:

- No unexplained semantic regression across the complete fixture matrix.
- No Excel or LibreOffice repair dialogs in the release fixture set.
- Import/export time and memory stay within the documented workbook budgets.
- Browser bundle impact is measured, not assumed.

### Milestone 7: Optional first-party ZIP backend

Only pursue this milestone if the remaining JSZip dependency materially harms
bundle size, platform support, or security review.

Possible deliverables:

- First-party ZIP reader/writer behind the existing archive interface.
- Streaming deflate/inflate or a carefully scoped stored-entry fallback.
- ZIP64 and data-descriptor coverage.
- Differential archive tests against JSZip, Info-ZIP, Excel, and LibreOffice.

This milestone is optional. A first-party OOXML layer with a small, replaceable
ZIP backend is already a successful architecture.

## Compatibility gates

Every milestone must maintain these gates:

- **Semantic:** values, formulas, formats, names, tables, filters, print setup,
  charts, and PivotTables retain the documented meaning.
- **Safety:** size limits, entry limits, XML limits, relationship validation,
  and malformed-file behavior are tested.
- **Interop:** generated files reopen in Excel and LibreOffice; imported files
  from both tools have expected outcomes.
- **Round-trip:** unsupported content is warned about or preserved opaquely;
  it is never silently deleted when the round-trip path promises preservation.
- **Performance:** large sheets do not require an avoidable whole-workbook DOM
  or unbounded intermediate strings.
- **Architecture:** no DOM, React, browser APIs, or Zustand below `apps/msheet`;
  no OOXML-shaped runtime state in the workbook model.
- **Validation:** package tests, workbook tests, `npm run check`, relevant
  builds, and Bun.WebView coverage pass for boundary-touching changes.

## Explicit non-goals

This roadmap does not promise:

- a full Excel clone;
- formula evaluation inside the OOXML package layer;
- support for legacy `.xls` or `.xlsb` formats;
- macro execution or external data refresh;
- byte-identical output after semantic edits;
- authoring every Excel chart family or every extension on day one;
- moving browser file effects into a headless package.

## Related documents

- [Everyday Spreadsheet Roadmap](./everyday-spreadsheet-roadmap.md)
- [XLSX Compatibility Baseline](./xlsx-compatibility.md)
- [Charts Roadmap](./charts-roadmap.md)
- [PivotTables Roadmap](./pivot-tables-roadmap.md)
