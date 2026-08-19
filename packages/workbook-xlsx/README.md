# @msheet/workbook-xlsx

The msheet-specific bridge between `@msheet/xlsx` and the canonical
`WorkbookDocument` from `@msheet/workbook`.

Use `workbookXlsxAdapter` for the generic byte-oriented adapter contract, or
`parseXlsxWorkbook` / `serializeXlsxWorkbook` when structured XLSX compatibility
warnings are needed directly. This package owns application compatibility
decisions; neither workbook nor session depends on it.

Its tests focus on mapping supported records, intentional approximation/loss,
diagnostic translation, and a small set of externally-authored end-to-end
fixtures. XLSX package validity and broad vendor-corpus coverage belong to
`@msheet/xlsx`.
