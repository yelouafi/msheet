import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type {
  GridRendererCellReader,
  GridRendererDisplaySettings,
} from "./grid-renderer-cell-source";

const GRID_RENDERER_CELL_READER: GridRendererCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export function useGridRendererCellStoreBridge(): {
  displaySettings: GridRendererDisplaySettings;
  reader: GridRendererCellReader;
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
  const displaySettings = useMemo<GridRendererDisplaySettings>(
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

  return useMemo(
    () => ({
      displaySettings,
      reader: GRID_RENDERER_CELL_READER,
      renderKey,
    }),
    [
      displaySettings,
      renderKey,
    ],
  );
}
