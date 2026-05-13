import { useMemo } from "react";
import {
  createGridCellReadContext,
  getGridCellReadModel,
  getGridCellReadModels,
} from "../store/grid-read-model";
import { useSelectionSpillAnchor } from "../store/fill-handle-selectors";
import { useFormulaRefs } from "../store/formula-editor-selectors";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  selectGridRendererState,
  type GridRendererState,
} from "./grid-renderer-state-selector";
import type {
  GridRendererCellReader,
} from "./grid-renderer-cell-source";

const GRID_RENDERER_CELL_READER: GridRendererCellReader = {
  createReadContext: createGridCellReadContext,
  getCellReadModel: getGridCellReadModel,
  getCellReadModels: getGridCellReadModels,
};

export function useGridRendererState(): GridRendererState {
  const activeSheet = useSpreadsheetStore((state) =>
    state.sheets[state.activeSheetId],
  );
  const activeSheetId = useSpreadsheetStore((state) => state.activeSheetId);
  const clipboard = useSpreadsheetStore((state) => state.clipboard);
  const clipboardMode = useSpreadsheetStore((state) => state.clipboardMode);
  const conditionalFormatInputRefs = useSpreadsheetStore((state) =>
    state.conditionalFormatInputRefs,
  );
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const editingCell = useSpreadsheetStore((state) => state.editingCell);
  const editingSheetId = useSpreadsheetStore((state) => state.editingSheetId);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const locale = useSpreadsheetStore((state) => state.locale);
  const selection = useSpreadsheetStore((state) => state.selection);
  const sheets = useSpreadsheetStore((state) => state.sheets);
  const showClipboardOverlay = useSpreadsheetStore((state) => state.showClipboardOverlay);
  const spreadsheetTables = useSpreadsheetStore((state) => state.tables);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const spillAnchor = useSelectionSpillAnchor();
  const cellFormulaRefs = useFormulaRefs();

  return useMemo(
    () => selectGridRendererState({
      activeSheet,
      activeSheetId,
      cellFormulaRefs,
      clipboard,
      clipboardMode,
      conditionalFormatInputRefs,
      dateOrderPreference,
      decimalSeparator,
      editingCell,
      editingSheetId,
      functionLanguage,
      locale,
      selection,
      sheets,
      showClipboardOverlay,
      spillAnchor,
      spreadsheetTables,
      thousandsSeparator,
    }, {
      reader: GRID_RENDERER_CELL_READER,
    }),
    [
      activeSheet,
      activeSheetId,
      cellFormulaRefs,
      clipboard,
      clipboardMode,
      conditionalFormatInputRefs,
      dateOrderPreference,
      decimalSeparator,
      editingCell,
      editingSheetId,
      functionLanguage,
      locale,
      selection,
      sheets,
      showClipboardOverlay,
      spillAnchor,
      spreadsheetTables,
      thousandsSeparator,
    ],
  );
}
