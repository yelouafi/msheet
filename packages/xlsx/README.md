# @msheet/xlsx

Standalone, headless XLSX reader and writer. It owns the format-native
`XlsxWorkbook` model and SpreadsheetML package parts; it has no dependency on
the msheet core, formula-language, workbook engine, session, renderer, app, or
browser APIs. Its only workspace dependency is the schema-neutral
`@msheet/ooxml` transport package.

```ts
import { readXlsx, writeXlsx } from "@msheet/xlsx";

const decoded = await readXlsx(bytes);
const nextBytes = await writeXlsx(decoded.workbook);
```

The model covers the intentionally supported XLSX subset. Unknown or
unsupported source content is not retained opaquely.

## Guarantees

The package owns the format-level conformance contract. Its local suite checks
the format-native reader and writer against a SHA-256-pinned LibreOffice,
Microsoft Excel/Apache POI, and Google Sheets corpus. The slower external lane
validates standalone `writeXlsx` output with Microsoft Open XML SDK and a
LibreOffice open/resave cycle.

```sh
npm --workspace @msheet/xlsx run test
npm --workspace @msheet/xlsx run test:xlsx:external
```

The corpus and its provenance live in `test-data/xlsx-corpus`. These guarantees
do not depend on `@msheet/workbook-xlsx` or any msheet application model.
