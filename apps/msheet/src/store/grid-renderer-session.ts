import { useSpreadsheetStore } from "./spreadsheet-store";
import { session } from "./spreadsheet-runtime";

export const gridRendererSession = {
  getDisplaySettings: () => session.getDisplaySettings(),
  getDocumentState: () => session.getDocumentState(),
  getFormulaRefs: () => session.getFormulaRefs(),
  getRendererUiState: () => ({
    conditionalFormatInputRefs: useSpreadsheetStore.getState().conditionalFormatInputRefs,
  }),
  getState: () => session.getState(),
  getStoredCellData: (
    row: number,
    col: number,
    sheetId?: string,
  ) => session.getStoredCellData(row, col, sheetId),
};
