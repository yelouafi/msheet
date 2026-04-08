import type { Worksheet } from "./core/types";

export interface SpreadsheetDocumentState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  config: { rows: number; cols: number };
}
