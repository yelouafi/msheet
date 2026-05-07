import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  CellCoord,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";

export interface SheetCanvasCellReader {
  createReadContext: typeof createGridCellReadContext;
  getCellReadModel: typeof getGridCellReadModel;
  getCellReadModels: typeof getGridCellReadModels;
}

export type SheetCanvasDisplaySettings = Pick<
  ReturnType<typeof useSpreadsheetStore.getState>,
  | "dateOrderPreference"
  | "decimalSeparator"
  | "functionLanguage"
  | "locale"
  | "thousandsSeparator"
>;

const SHEET_CANVAS_CELL_READER: SheetCanvasCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export function useSheetCanvasStoreBridge(): {
  activeCell: CellCoord;
  cellReader: SheetCanvasCellReader;
  displaySettings: SheetCanvasDisplaySettings;
  renderKey: string;
  tables: SpreadsheetTable[];
} {
  const activeCell = useSpreadsheetStore((state) => state.selection.activeCell);
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const locale = useSpreadsheetStore((state) => state.locale);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const allTables = useSpreadsheetStore((state) => state.tables);
  const renderKey = useSpreadsheetStore((state) => {
    const sheet = state.sheets[state.activeSheetId];
    return JSON.stringify({
      activeSheetId: state.activeSheetId,
      cells: sheet?.cells ?? {},
      conditionalFormats: sheet?.conditionalFormats ?? [],
      editingCell: state.editingCell,
      editingSheetId: state.editingSheetId,
      merges: sheet?.merges ?? {},
      selection: state.selection,
      tables: Object.values(state.tables)
        .filter((table) => table.sheetId === state.activeSheetId)
        .map((table) => ({
          id: table.id,
          name: table.name,
          range: table.range,
          hasHeaders: table.hasHeaders,
        })),
    });
  });
  const displaySettings = useMemo<SheetCanvasDisplaySettings>(
    () => ({
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    }),
    [
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    ],
  );
  const tables = useMemo(
    () => Object.values(allTables).filter((table) => table.sheetId === activeSheetId),
    [activeSheetId, allTables],
  );

  return {
    activeCell,
    cellReader: SHEET_CANVAS_CELL_READER,
    displaySettings,
    renderKey,
    tables,
  };
}
