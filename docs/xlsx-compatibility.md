# XLSX Compatibility Baseline

Updated: 2026-08-03

Status: Baseline 2B.1

This matrix describes the first safe XLSX interchange increment. It covers
`.xlsx` workbooks only; legacy `.xls`, macro-enabled `.xlsm`, and binary
`.xlsb` files are not accepted.

## Outcome vocabulary

- `preserved`: imported and exported as durable spreadsheet meaning.
- `approximated`: mapped to the closest supported representation with a
  compatibility warning where the difference matters.
- `flattened`: visible content is retained but richer semantics are removed.
- `unsupported`: not represented in the runtime model; recognized content
  produces a structured warning.

## Baseline matrix

| Feature | Import | Export | Notes |
| --- | --- | --- | --- |
| Sheet names and order | preserved | preserved | Sheet visibility is not yet mapped. |
| Text, numbers, booleans | preserved | preserved | Numeric values use the workbook's canonical number representation. |
| Dates and times | preserved | preserved | Stored as spreadsheet serials with compatible number formats. |
| Formulas | preserved | preserved | Formula text is canonical A1 syntax; msheet recalculates after import. Unsupported functions remain visible as formula errors. |
| Formula cached results | approximated | preserved | Imported cached results are replaced by msheet recalculation. |
| Literal Excel error cells | flattened | preserved | Imported as visible text because msheet does not yet have durable literal-error input. |
| Font family, size, bold, italic, underline, strike | preserved | preserved | Rich text runs inside one cell are flattened to plain text. |
| Text and solid-fill colors | approximated | preserved | Direct RGB colors are preserved. Theme/indexed colors use msheet defaults and warn. |
| Horizontal/vertical alignment, wrapping, indent | preserved | preserved | Rotation, shrink-to-fit, special alignment, and clip behavior are approximated or unsupported. |
| Number formats | preserved | preserved | Excel format codes are retained as display-format strings. |
| Cell borders | approximated | approximated | Common solid, dotted, dashed, double, and width variants are mapped. Diagonal borders are unsupported. |
| Merged cells | preserved | preserved | Merge anchors and ranges round-trip. |
| Column widths and row heights | approximated | approximated | Excel character/point units are converted to and from grid pixels. |
| Hidden rows and columns | preserved | preserved | Filter-hidden rows export as hidden rows until filter semantics are mapped. |
| Frozen panes | preserved | preserved | Split panes are unsupported. |
| Named ranges | unsupported | unsupported | Added in the next workbook-semantics increment. |
| Tables and filters | unsupported | flattened | Exports retain materialized cells and current hidden-row presentation. |
| Conditional formats | unsupported | unsupported | Base cell formatting remains intact. |
| Print settings | unsupported | unsupported | Native `.msheet` files remain the lossless format for print setup. |
| Data validation | unsupported | unsupported | Planned with Milestone 3's durable validation model. |
| Hyperlinks | flattened | unsupported | Imported as display text with a warning. |
| Notes/comments | unsupported | unsupported | Recognized notes produce a warning. |
| Charts and sheet images | unsupported | unsupported | Recognized archive parts and msheet sheet objects produce warnings. |
| PivotTables, slicers, timelines | flattened | flattened | Existing materialized grid cells remain; semantic definitions are not mapped. |
| Macros and external links | unsupported | unsupported | Recognized archive parts produce warnings. |
| Unknown/custom XML content | unsupported | unsupported | Opaque round-trip preservation is not part of 2B.1. |

## Safety and warnings

Import validates the ZIP/XLSX envelope before replacing the active document.
Malformed files, workbooks without worksheets, archives over 50 MiB compressed,
archives over 250 MiB expanded, and archives with more than 10,000 entries fail
without changing the current workbook.

The headless adapter returns structured warning codes for recognized semantic
loss. The app reports warning counts after open and download instead of
silently presenting the operation as lossless. Native `.msheet` remains the
lossless portable format while this matrix contains non-preserved outcomes.

## Regression coverage

- Workbook tests exercise real XLSX byte generation and parsing for values,
  formulas, core formatting, merges, dimensions, hidden axes, and frozen panes.
- Session tests cover the asynchronous XLSX export facet.
- DOM tests cover download, atomic open, file identity, warning presentation,
  and malformed-file safety.
- Bun.WebView smoke coverage verifies the browser Blob/File round trip and
  lazy-loaded XLSX runtime in a real browser.
