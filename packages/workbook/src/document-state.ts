import type { NamedRange, SpreadsheetTable, Worksheet } from "@msheet/core/types";

export interface SpreadsheetDocumentState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  config: { rows: number; cols: number };
}
