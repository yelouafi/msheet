import type { NamedRange, Worksheet } from "./core/types";

export interface SpreadsheetDocumentState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  config: { rows: number; cols: number };
}
