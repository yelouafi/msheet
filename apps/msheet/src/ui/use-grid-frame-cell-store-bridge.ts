import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  GridFrameCellReader,
  GridFrameDisplaySettings,
} from "./grid-frame-source";

const GRID_FRAME_CELL_READER: GridFrameCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export function useGridFrameCellStoreBridge(): {
  cellReader: GridFrameCellReader;
  displaySettings: GridFrameDisplaySettings;
  renderKey: string;
} {
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const locale = useSpreadsheetStore((state) => state.locale);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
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
  const displaySettings = useMemo<GridFrameDisplaySettings>(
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

  return {
    cellReader: GRID_FRAME_CELL_READER,
    displaySettings,
    renderKey,
  };
}
