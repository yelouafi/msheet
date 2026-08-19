# Apache POI Excel fixture provenance

These binary workbooks are a pinned subset of Apache POI's mature XSSF
regression corpus. Their `docProps/app.xml` metadata identifies Microsoft
Excel or Microsoft Excel Online as the producer, and the cited POI tests assert
the imported semantics. Tests never download fixtures at runtime.

- Upstream repository: <https://github.com/apache/poi>
- Pinned revision: `29c9cacc354613eedf6c7ee24007a597f64c1951`
- Upstream directory: `test-data/spreadsheet/`
- Upstream license: <https://github.com/apache/poi/blob/29c9cacc354613eedf6c7ee24007a597f64c1951/LICENSE>

Vendored files:

| File | Producer metadata | Primary upstream assertion |
| --- | --- | --- |
| `WidthsAndHeights.xlsx` | Microsoft Excel Online 16.0300 | `TestXSSFSheet.testCustomWidthAndHeight` |
| `WithConditionalFormatting.xlsx` | Microsoft Excel 14.0300 | `TestXSSFConditionalFormatting.testRead` and `BaseTestConditionalFormatting.testRead` |
| `TwoSheetsOneHidden.xlsx` | Microsoft Excel 12.0000 | `BaseTestSheetHiding.testHideUnHideFlags` |
| `WithVariousData.xlsx` | Microsoft Excel 12.0000 | `TestCommentsTable.existing` |

`packages/xlsx/external-tests/xlsx-corpus-manifest.ts` records the SHA-256
digest, normalized format-native expectations, and exact known-gap ratchet for
each file. When updating, pin a new full POI revision and review every changed
digest and assertion.
