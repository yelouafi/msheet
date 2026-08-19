# @msheet/xlsx

Standalone, headless XLSX reader and writer. It owns the format-native
`XlsxWorkbook` model and SpreadsheetML package parts; it has no dependency on
the msheet workbook engine, session, renderer, app, or browser APIs.

```ts
import { readXlsx, writeXlsx } from "@msheet/xlsx";

const decoded = await readXlsx(bytes);
const nextBytes = await writeXlsx(decoded.workbook);
```

The model covers the intentionally supported XLSX subset. Unknown or
unsupported source content is not retained opaquely.
