# OOXML I/O Roadmap

Updated: 2026-08-20

Status: production cutover and intentional scope complete; JSZip retained

## North star

`msheet` owns a small, headless, loss-aware OOXML layer that converts between
durable workbook meaning and portable `.xlsx` files:

```text
.xlsx bytes
  -> @msheet/ooxml archive, XML, and relationship validation
  -> @msheet/xlsx SpreadsheetML model
  -> @msheet/workbook-xlsx semantic adapter
  -> WorkbookDocument + structured warnings

WorkbookDocument
  -> @msheet/workbook-xlsx semantic adapter
  -> @msheet/xlsx SpreadsheetML writer
  -> @msheet/ooxml deterministic package writer
  -> new .xlsx bytes + structured warnings
```

This is not a full Excel clone. Native `.msheet` is the lossless application
format; XLSX is a documented, lossy interchange format.

## Boundaries

`@msheet/ooxml` owns:

- deterministic ZIP archive read/write behind a backend-neutral API;
- secure XML tokenization and deterministic XML writing;
- content-type and OPC relationship parsing/writing;
- package-graph validation and archive/XML safety limits.

`@msheet/xlsx` owns:

- the format-native `XlsxWorkbook` model;
- SpreadsheetML parts, records, and codecs;
- `readXlsx` and `writeXlsx` without an msheet workbook dependency.
- its own format-level address/name, formula-reference, color, comment, print,
  and protection primitives; its only workspace dependency is `@msheet/ooxml`.
- the pinned vendor corpus and direct Microsoft Open XML SDK/LibreOffice
  interoperability guarantee for standalone output.

`@msheet/workbook-xlsx` owns:

- `XlsxWorkbook`-to-`WorkbookDocument` semantic mapping;
- compatibility warnings, normalization, and omission policy;
- canonical `parseXlsxWorkbook` and `serializeXlsxWorkbook` APIs.
- focused mapping tests plus representative external-fixture integration smoke
  coverage, rather than the format corpus itself.

`@msheet/workbook` owns only the format-neutral durable document and engine.
Session and renderer do not reference any storage format. The app registers
adapters and owns File/Blob/download behavior.

The OOXML package is schema-neutral and has no workbook, session, React, DOM,
browser, or Zustand dependency. Workbook semantics never move into it.

## Deliberate loss policy

The codec does not preserve unknown or unsupported OOXML opaquely. Import
retains only supported durable meaning. Export creates a clean package from
that meaning, so unknown parts, macros, external links, slicers, unsupported
drawings, custom XML, and other unmodeled content are omitted. Recognized loss
or meaningful normalization produces a structured warning.

This replaces the earlier opaque-preservation proposal. Correct opaque replay
would require a second hidden document model plus invalidation rules for every
sheet, range, relationship, drawing, calculation, and metadata edit, yet still
could not promise fidelity. The simpler contract is testable and honest.

## Completed milestones

### 0. Contract and fixtures

- Defined preservation, approximation, flattening, unsupported outcomes, and
  structured warning codes.
- Pinned a provenance-backed LibreOffice, Apache POI/Excel, and Google Sheets
  corpus with exact semantic ratchets.

### 1. Archive transport

- Added deterministic archive writing, central-directory preflight, explicit
  compressed/expanded/part/entry limits, and rejection of unsafe names,
  encryption, unsupported compression, multi-disk archives, and ZIP64.
- Kept JSZip internal so no backend type crosses the public boundary.

### 2. Secure XML and OPC graph

- Added bounded namespace-aware XML tokenization and deterministic writing
  without DTD or custom-entity processing.
- Added strict content types, relationships, target resolution, relationship
  allocation, and whole-package graph validation.

### 3. Core XLSX

- Implemented sheets, cells, formulas, arrays, cached results, styles, colors,
  borders, dimensions, merges, panes, dates, names, and recalculation mapping.
- Added malformed-package, safety-limit, deterministic-output, corpus, and
  external-schema tests.

### 4. Everyday semantics

- Implemented tables, worksheet/table filter predicates and sorts, row/column
  outline groups, conditional formats, validation, hyperlinks, legacy notes,
  threaded comments, print settings, protection, worksheet tab colors, and
  workbook custom colors.
- Completed standard-rule export for exact text and preserve formula-driven
  text and absolute-date conditional semantics as equivalent expression rules.
- Added linked x14 data-bar metadata for durable negative and axis colors while
  retaining a standard fallback for older consumers.
- Made every unsupported subset explicit through warning or rejection.

### 5. Drawings and analysis

- Implemented embedded images and supported range/combo/secondary-axis charts
  with deterministic relationships, anchors, caches, and normalized styles.
- Implemented supported local range/table PivotTables, grouping, advanced
  filters/sorts, shared caches, and PivotChart bindings.
- Added Microsoft Open XML SDK and LibreOffice gates for generated packages.

### 6. Production cutover

- Replaced the ExcelJS adapter with the owned XLSX reader/writer and workbook adapter.
- Made the app-hosted adapter registry the production path.
- Removed ExcelJS, its fallback path, and dual-codec test terminology.
- Consolidated local corpus and external-consumer commands.
- Chose warning-and-omit semantics instead of opaque preservation.

## Archive backend decision

JSZip remains the intentional internal archive backend of `@msheet/ooxml`; no
replacement is planned. Reconsider that decision only if measured bundle size,
platform support, performance, or a security review establishes a concrete
need. Any future replacement must stay behind the existing archive API and pass
differential archive, fixture, safety, and external-consumer tests.

## Compatibility gates

Every future XLSX slice must maintain:

- semantic tests for the durable meaning it claims to preserve;
- exact warning tests for normalization and recognized loss;
- malformed archive/XML/relationship and resource-limit tests;
- deterministic writer tests;
- pinned external fixtures where practical;
- Microsoft Open XML SDK and LibreOffice validation for boundary-heavy output;
- package builds, `npm run check`, and relevant session/app/browser tests.

## Explicit non-goals

- byte-identical XLSX round trips;
- opaque preservation of unsupported content;
- `.xls`, `.xlsb`, or `.xlsm` support;
- macro execution or external-data refresh;
- formula evaluation in `@msheet/ooxml` or `@msheet/xlsx`;
- authoring every Excel extension, chart family, or collaboration service;
- moving browser file effects below `apps/msheet`.

## Related documents

- [XLSX Compatibility Contract](./xlsx-compatibility.md)
- [XLSX Conformance Harness](./xlsx-conformance-harness.md)
- [Everyday Spreadsheet Roadmap](./everyday-spreadsheet-roadmap.md)
- [Charts Roadmap](./charts-roadmap.md)
- [PivotTables Roadmap](./pivot-tables-roadmap.md)
