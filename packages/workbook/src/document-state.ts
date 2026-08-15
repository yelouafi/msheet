import type {
  NamedRange,
  SheetObject,
  SpreadsheetTable,
  Worksheet,
} from "@msheet/core/types";
import type {
  PivotSource,
  PivotSourceId,
  PivotTableId,
  SpreadsheetPivotTable,
} from "./pivot";

export interface SpreadsheetDocumentState {
  sheets: Record<string, Worksheet>;
  sheetOrder: string[];
  namedRanges: Record<string, NamedRange>;
  tables: Record<string, SpreadsheetTable>;
  pivotSources: Record<PivotSourceId, PivotSource>;
  pivotTables: Record<PivotTableId, SpreadsheetPivotTable>;
  sheetObjects: Record<string, SheetObject>;
  config: { rows: number; cols: number };
}
