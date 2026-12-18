# `@msheet/xlsx`

A standalone, headless XLSX reader and writer for TypeScript.

`@msheet/xlsx` converts SpreadsheetML workbooks to and from a typed,
format-native `XlsxWorkbook` model. It handles the XLSX package structure,
workbook and worksheet parts, cells, formulas, styles, tables, charts, and
other supported spreadsheet features without depending on the msheet
application or workbook engine.

The package uses `Uint8Array`, `ArrayBuffer`, and plain TypeScript records. It
has no React, DOM, canvas, state-management, or formula-engine dependency. Its
only package-format dependency is the schema-neutral `@msheet/ooxml` layer.

## Escaped SpreadsheetML strings

`spreadsheetml-xstring.ts` owns the shared read/write ST_Xstring field registry,
checked against ECMA-376 `sml.xsd` and `dml-chart.xsd`, and the
[MS-XLSX validation](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/89029dfc-1ca8-4ff9-afe0-46f9454d09c6)
and [formula](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/8e937c5e-8b74-4f10-bdf8-1d75faf211b9)
extensions. Each text element is decoded after joining its text, CDATA and
entities, before concatenating rich-text runs. Encoding preserves CR, controls,
lone surrogates and literal escape spellings. Raw forbidden XML input retains
the parser's U+FFFD tolerance.

The registry classifies schema fields; supported feature records still determine
what metadata is retained. For example, even/first-page headers, named cell
styles and presentation-only Pivot captions retain their existing import losses.
DrawingML text, threaded comments, relationship targets, custom style definition
names and Pivot style names use their ordinary XML string semantics.

Writers replace XML-forbidden characters in ordinary XML fields with U+FFFD.
`writeXlsx(workbook, onWarning)` and `encodeXlsxCoreWorkbook(workbook, onWarning)`
report one `unsupported-content` warning per affected field kind, with its sheet
when known. Part writers retain these diagnostics with their output bytes until
the package writer can attach sheet ownership. This policy is local to XLSX;
the generic OOXML writer remains strict.

## Why `@msheet/xlsx`?

- **Application independent.** Read and write XLSX files without adopting an
  editor, calculation engine, or application document model.
- **Typed format model.** Work directly with explicit records for workbook,
  worksheet, cell, style, table, chart, validation, and PivotTable semantics.
- **Compatibility aware.** Import returns structured warnings when recognized
  source content is approximated, flattened, or unsupported.
- **Defensive input handling.** Archive, OPC graph, XML, coordinates, formulas,
  relationships, and model invariants are validated before use.
- **Interoperable output.** Generated workbooks are tested with Microsoft Open
  XML SDK and a LibreOffice open/resave cycle.

## Installation

```sh
npm install @msheet/xlsx
```

The package is ESM and includes TypeScript types.

## Quick start: read an XLSX file

`readXlsx` returns both the format-native workbook and any compatibility
warnings discovered during import.

```ts
import { readFile } from "node:fs/promises";
import { readXlsx } from "@msheet/xlsx";

const bytes = await readFile("input.xlsx");
const { workbook, warnings } = await readXlsx(bytes);

console.log(workbook.sheets.map((sheet) => sheet.name));

const firstSheet = workbook.sheets[0];
if (firstSheet) {
  for (const cell of firstSheet.cells) {
    console.log({ row: cell.row, col: cell.col, value: cell.value });
  }
}

for (const warning of warnings) {
  console.warn(warning.code, warning.sheetName, warning.message);
}
```

Rows and columns in the model are zero-based: `{ row: 0, col: 0 }` is cell
`A1`. Formula expressions and range strings still use normal SpreadsheetML A1
notation.

## Create a workbook

The minimum writable model contains workbook calculation settings, at least
one style, and at least one visible worksheet.

```ts
import { writeFile } from "node:fs/promises";
import { writeXlsx, type XlsxWorkbook } from "@msheet/xlsx";

const workbook: XlsxWorkbook = {
  dateSystem: "1900",
  calculationMode: "automatic",
  fullCalculationOnLoad: true,
  styles: [
    {},
    {
      font: { bold: true, color: "#ffffff" },
      fillColor: "#1f4e78",
      alignment: { horizontal: "center" },
    },
    { numberFormat: "$#,##0.00" },
  ],
  sheets: [
    {
      name: "Revenue",
      visibility: "visible",
      showGridlines: true,
      frozenRows: 1,
      frozenColumns: 0,
      columns: [
        { min: 0, max: 0, width: 18 },
        { min: 1, max: 1, width: 14 },
      ],
      rows: [],
      cells: [
        {
          row: 0,
          col: 0,
          value: { kind: "string", value: "Plan" },
          styleIndex: 1,
        },
        {
          row: 0,
          col: 1,
          value: { kind: "string", value: "Revenue" },
          styleIndex: 1,
        },
        {
          row: 1,
          col: 0,
          value: { kind: "string", value: "Basic" },
        },
        {
          row: 1,
          col: 1,
          value: { kind: "number", value: 1250 },
          styleIndex: 2,
        },
        {
          row: 2,
          col: 0,
          value: { kind: "string", value: "Pro" },
        },
        {
          row: 2,
          col: 1,
          value: { kind: "number", value: 3100 },
          styleIndex: 2,
        },
        {
          row: 3,
          col: 0,
          value: { kind: "string", value: "Total" },
        },
        {
          row: 3,
          col: 1,
          formula: { kind: "ordinary", expression: "SUM(B2:B3)" },
          value: { kind: "number", value: 4350 },
          styleIndex: 2,
        },
      ],
      merges: [],
    },
  ],
};

const output = await writeXlsx(workbook);
await writeFile("revenue.xlsx", output);
```

`@msheet/xlsx` stores formulas and cached results but does not calculate them.
In the total cell above, `formula.expression` is the formula source and `value`
is the cached result shown before a spreadsheet application recalculates the
workbook. `fullCalculationOnLoad: true` requests a full recalculation from the
consumer.

## Modify and export an imported workbook

Model records are readonly at the type level. Create replacement records for
the parts you want to change, then pass the resulting workbook to `writeXlsx`.

```ts
import {
  readXlsx,
  writeXlsx,
  type XlsxWorkbook,
} from "@msheet/xlsx";

const decoded = await readXlsx(sourceBytes);
const firstSheet = decoded.workbook.sheets[0];

if (!firstSheet) {
  throw new Error("The workbook has no worksheets.");
}

const updatedWorkbook: XlsxWorkbook = {
  ...decoded.workbook,
  sheets: [
    {
      ...firstSheet,
      cells: [
        ...firstSheet.cells.filter((cell) => cell.row !== 0 || cell.col !== 0),
        {
          row: 0,
          col: 0,
          value: { kind: "string", value: "Updated" },
        },
      ],
    },
    ...decoded.workbook.sheets.slice(1),
  ],
};

const outputBytes = await writeXlsx(updatedWorkbook);
```

The writer validates duplicate coordinates, sheet names, style references,
formula families, tables, drawings, PivotTables, and other cross-record
invariants before serializing.

## Workbook model

The public model is deliberately close to supported SpreadsheetML semantics.
It does not depend on an application-specific cell or document abstraction.

| Area | Supported model records |
| --- | --- |
| Workbook | 1900/1904 date systems, calculation mode, recalc-on-load, custom colors, defined names |
| Worksheets | Visibility, tab color, gridlines, frozen rows/columns, raw sheet-view zoom attributes (`zoomScale`, `zoomScaleNormal`, `view`), merges, row and column dimensions, outline groups |
| Cells | Strings, finite numbers, booleans, strict ISO-8601 dates, error values, formulas, cached results, style references |
| Formulas | Ordinary, shared, array, and dynamic-array records; imported data-table formulas |
| Styles | Number formats, fonts, solid fills, alignment, borders, and cell protection |
| Data features | AutoFilters, value/color sorts, tables, totals, conditional formats, data validation, hyperlinks |
| Comments | Legacy notes, threaded comments, people, and mentions |
| Visuals | Embedded PNG/JPEG/GIF images and column, bar, line, area, pie, doughnut, and scatter charts |
| Analysis | PivotCaches, PivotTables, field placement, filters, aggregates, layouts, sorts, and supported grouping metadata |
| Page setup | Print areas, titles, breaks, orientation, paper size, margins, scaling, headers, and footers |
| Protection | Worksheet permissions, legacy or modern verifiers, and editable ranges |

AutoFilter value records support ordered `dateGroups` alongside values and blank
inclusion. The reader accepts either child order; the writer emits values before
groups and rejects malformed records. Non-Gregorian groups are marked `calendar`
in `unsupportedColumns`; malformed groups are marked `dateGroup`.

Built-in time formats 46 and 47 use `[h]:mm:ss` and `mm:ss.0`, respectively.
The colon in 47 follows Excel rendering; ECMA's `mmss.0` spelling is a typo.
A custom `mmss.0` definition remains literal and is not mapped to built-in 47.

The model is an intentionally supported subset, not an object model for every
element ever emitted by Excel. In particular, data-table formulas can be
imported but are not currently exportable.

## Cell and formula conventions

- Cell, row, column, sheet, style, and range coordinates in records are
  zero-based unless a type explicitly describes an XLSX identifier.
- Range endpoints are inclusive.
- Formula expressions are stored without a leading `=`.
- A formula cell may also carry a cached `value`; the package does not evaluate
  formulas.
- Date cells use strict ISO-8601 date-time strings. Valid offsets are normalized
  to canonical UTC during a write/read round trip.
- RGB colors use six-digit hex strings such as `#1f4e78`.
- Ordinary font/fill/border colors retain named theme references and tints when
  the source palette has all 12 resolvable slots. `defaultFontColor` retains
  font0's color specification. Incomplete schemes import no `colorTheme` and
  source-resolve usable references to RGB with compatibility diagnostics.
  Numeric SpreadsheetML slots use `lt1`, `dk1`, `lt2`, `dk2`, accents, hyperlinks;
  internal DrawingML named order and chart aliases retain their existing meaning.
  Exports write theme/tint or RGB attributes as authored and always emit a complete
  explicit palette. Theme fonts/effects are defaults, not source preservation.
  DXFs, charts, tabs and MRU colors remain concrete with existing loss diagnostics.
  Generic custom table/Pivot styles carry names, applicability flags, element
  types/sizes and concrete DXF references; application recipes belong to adapters.
- `styleIndex` refers to `workbook.styles`; index `0` is the base style.

Modern Excel functions may contain `_xlfn.` compatibility prefixes in the XML.
The formula helpers normalize those prefixes on import and restore the known
prefix for export.

```ts
import {
  normalizeSpreadsheetFormula,
  serializeSpreadsheetFormula,
} from "@msheet/xlsx";

normalizeSpreadsheetFormula("_xlfn._xlws.FILTER(A1:A10,A1:A10>0)");
// FILTER(A1:A10,A1:A10>0)

serializeSpreadsheetFormula("SEQUENCE(3)");
// _xlfn.SEQUENCE(3)
```

These helpers transform supported function names; they do not parse, validate,
or calculate a formula.

## Compatibility warnings

An XLSX file can be valid while containing semantics outside this package's
supported model. `readXlsx` reports recognized approximation or loss as
`XlsxWarning` records:

```ts
interface XlsxWarning {
  code: XlsxWarningCode;
  message: string;
  sheetName?: string;
}
```

Warning codes cover areas such as unsupported cell styles, rich text,
dimensions, conditional formats, data validation, external links, macros,
tables and filters, charts, images and other sheet objects, notes, PivotTables,
print settings, protection, visibility, and named ranges.

Warnings do not stop import. They let a host application decide whether to
continue, show a review step, or prevent an overwrite. A typical import flow
should surface them before saving over the source file.

```ts
const decoded = await readXlsx(bytes);

if (decoded.warnings.length > 0) {
  for (const warning of decoded.warnings) {
    const location = warning.sheetName ? ` (${warning.sheetName})` : "";
    console.warn(`[${warning.code}]${location} ${warning.message}`);
  }
}
```

## Round-trip policy

`@msheet/xlsx` preserves the supported format-native model. It does not retain
unknown package parts or unsupported XML opaquely.

That distinction matters for read-modify-write workflows: macros, external
links, unsupported extension metadata, or unsupported presentation details may
be omitted from the exported workbook. Compatibility warnings identify
recognized cases, but the package should not be used as a byte-preserving OOXML
editor.

Use the decoded `workbook` as the durable source of truth, and keep the original
file when exact retention of unsupported content matters.

## Browser usage

The codec itself is headless. Browser hosts can provide a `File` or
`ArrayBuffer`, then wrap the resulting bytes in a download `Blob`.

```ts
import {
  XLSX_WORKBOOK_MIME_TYPE,
  readXlsx,
  writeXlsx,
} from "@msheet/xlsx";

const decoded = await readXlsx(await file.arrayBuffer());
const output = await writeXlsx(decoded.workbook);

const downloadBuffer = new ArrayBuffer(output.byteLength);
new Uint8Array(downloadBuffer).set(output);

const blob = new Blob([downloadBuffer], {
  type: XLSX_WORKBOOK_MIME_TYPE,
});
```

The package does not select files, create object URLs, or trigger downloads;
those remain host responsibilities.

## Errors and defensive limits

Malformed files, invalid workbook models, and resource-limit failures throw
`XlsxWorkbookFormatError` with a stable `code`:

- `empty-workbook` — no worksheet was found or supplied;
- `file-too-large` — archive or XML resource limits were exceeded;
- `invalid-file` — the XLSX package, SpreadsheetML, or model is invalid.

```ts
import {
  XlsxWorkbookFormatError,
  readXlsx,
} from "@msheet/xlsx";

try {
  const decoded = await readXlsx(untrustedBytes);
  console.log(decoded.workbook.sheets.length);
} catch (error) {
  if (error instanceof XlsxWorkbookFormatError) {
    console.error(error.code, error.message);
  }
  throw error;
}
```

The high-level reader inherits `@msheet/ooxml`'s defensive archive and XML
defaults, including pre-decompression ZIP validation and compressed, expanded,
per-part, entry-count, XML-size, nesting, attribute, and token limits.

For callers that need custom archive limits or direct package-part access, use
the lower-level codec together with `@msheet/ooxml`:

```ts
import { readOoxmlArchive } from "@msheet/ooxml";
import { decodeXlsxCoreWorkbook } from "@msheet/xlsx";

const pkg = await readOoxmlArchive(bytes, {
  maxCompressedBytes: 10 * 1024 * 1024,
  maxUncompressedBytes: 50 * 1024 * 1024,
});

const decoded = decodeXlsxCoreWorkbook(pkg);
```

If you import `@msheet/ooxml` directly, declare it as a direct dependency of
your project.

## Low-level package API

Most consumers should use `readXlsx` and `writeXlsx`. The lower-level API is
available for tooling that already owns an OPC package pipeline:

```ts
import {
  decodeXlsxCoreWorkbook,
  encodeXlsxCoreWorkbook,
} from "@msheet/xlsx";

const decoded = decodeXlsxCoreWorkbook(ooxmlPackage);
const nextPackage = encodeXlsxCoreWorkbook(decoded.workbook);
```

`decodeXlsxCoreWorkbook` accepts an `OoxmlPackage` and returns the same workbook
plus warnings as `readXlsx`. `encodeXlsxCoreWorkbook` validates the model and
returns an `OoxmlPackage` without creating the outer ZIP archive.

## API overview

| Area | Main exports |
| --- | --- |
| High-level codec | `readXlsx`, `writeXlsx` |
| Workbook model | `XlsxWorkbook`, `DecodedXlsxWorkbook`, and the exported `XlsxCore*` record types |
| Diagnostics | `XlsxWarning`, `XlsxWarningCode`, `XlsxWorkbookFormatError` |
| File metadata | `XLSX_WORKBOOK_EXTENSION`, `XLSX_WORKBOOK_MIME_TYPE` |
| OPC-level codec | `decodeXlsxCoreWorkbook`, `encodeXlsxCoreWorkbook` |
| Formula compatibility | `normalizeSpreadsheetFormula`, `serializeSpreadsheetFormula` |
| PivotTable XML | `parseSpreadsheetMlPivotTableDefinition`, `writeSpreadsheetMlPivotTableDefinition` |

## Architecture boundary

`@msheet/xlsx` owns SpreadsheetML and XLSX-format concerns only. It does not:

- calculate formulas or provide spreadsheet functions;
- manage selection, editing, undo/redo, or clipboard behavior;
- render a grid, chart, or worksheet UI;
- depend on `@msheet/workbook`, session, renderer, interaction, or the app;
- map XLSX records into an application-specific workbook model.

Applications that use `@msheet/workbook` can opt into the separate
`@msheet/workbook-xlsx` bridge. External users can consume `@msheet/xlsx`
directly with no msheet application dependency.

## Interoperability and development

The format-level conformance suite uses a SHA-256-pinned, 19-file corpus from
LibreOffice, Microsoft Excel fixtures curated through Apache POI, and Google
Sheets. It checks supported semantics on import and again after standalone
export and re-import.

From the msheet repository root:

```sh
npm --workspace @msheet/xlsx run build
npm --workspace @msheet/xlsx run test
```

The slower external lane validates generated files with Microsoft Open XML SDK
and checks that LibreOffice can open, resave, and re-import them:

```sh
npm --workspace @msheet/xlsx run test:xlsx:external
```

Corpus files and their provenance are pinned under `test-data/xlsx-corpus`; the
test suite performs no fixture downloads at runtime.

Cell strings expose raw `runs` for shared and inline rich text. A missing run
`font` means no rPr; an empty `font` is an rPr with no recognised properties. Excel treats both
as cell-font inheritance before the first non-empty rPr and font-0 inheritance
afterwards; strings with only missing or empty rPr use the cell font throughout.
The decoded workbook exposes resolved `defaultFont` (font 0) alongside the existing `defaultFontColor`; decoded `styleFonts` records
the source font selected by each cell XF, including empty fonts and font 0; interpreting overrides and
approximating unsupported effects belongs to adapters. Phonetic runs are ignored,
as are rPr numeric family, charset and scheme (scheme is also ignored for cell
fonts). Export preserves run boundaries and writes no run-font scheme.
