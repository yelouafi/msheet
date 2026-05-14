import { useSpreadsheetStore } from "./spreadsheet-store";
import { session } from "./spreadsheet-runtime";

export const gridRendererSession = {
  getDisplaySettings: () => session.getDisplaySettings(),
  getDocumentState: () => session.getDocumentState(),
  getFormulaRefs: () => session.getFormulaRefs(),
  getRendererUiState: () => {
    const {
      conditionalFormatInputRefs,
      showClipboardOverlay,
    } = useSpreadsheetStore.getState();

    return {
      conditionalFormatInputRefs,
      showClipboardOverlay,
    };
  },
  getState: () => session.getState(),
  getStoredCellData: (
    row: number,
    col: number,
    sheetId?: string,
  ) => session.getStoredCellData(row, col, sheetId),
};
