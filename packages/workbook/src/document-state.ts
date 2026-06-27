import type {
  NamedRange,
  SheetObject,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";

export interface SpreadsheetDocumentState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  sheetObjects: Record<string, SheetObject>;
  config: { rows: number; cols: number };
}
