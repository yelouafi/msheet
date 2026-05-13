import { useMemo } from "react";
import { useShallow } from "zustand/react/shallow";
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
  type SelectGridRendererStateInput,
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

type GridRendererStoreInput = Omit<
  SelectGridRendererStateInput,
  "cellFormulaRefs" | "spillAnchor"
>;

function selectGridRendererStoreInput(
  state: ReturnType<typeof useSpreadsheetStore.getState>,
): GridRendererStoreInput {
  return {
    activeSheet: state.sheets[state.activeSheetId],
    activeSheetId: state.activeSheetId,
    clipboard: state.clipboard,
    clipboardMode: state.clipboardMode,
    conditionalFormatInputRefs: state.conditionalFormatInputRefs,
    dateOrderPreference: state.dateOrderPreference,
    decimalSeparator: state.decimalSeparator,
    editingCell: state.editingCell,
    editingSheetId: state.editingSheetId,
    functionLanguage: state.functionLanguage,
    locale: state.locale,
    selection: state.selection,
    sheets: state.sheets,
    showClipboardOverlay: state.showClipboardOverlay,
    spreadsheetTables: state.tables,
    thousandsSeparator: state.thousandsSeparator,
  };
}

export function useGridRendererState(): GridRendererState {
  const storeInput = useSpreadsheetStore(
    useShallow(selectGridRendererStoreInput),
  );
  const spillAnchor = useSelectionSpillAnchor();
  const cellFormulaRefs = useFormulaRefs();

  return useMemo(
    () => selectGridRendererState({
      ...storeInput,
      cellFormulaRefs,
      spillAnchor,
    }, {
      reader: GRID_RENDERER_CELL_READER,
    }),
    [
      cellFormulaRefs,
      spillAnchor,
      storeInput,
    ],
  );
}
