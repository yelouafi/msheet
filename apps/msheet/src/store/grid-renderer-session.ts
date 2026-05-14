import { useSpreadsheetStore } from "./spreadsheet-store";
import { session } from "./spreadsheet-runtime";

export const gridRendererSession = {
  getDisplaySettings: () => {
    const {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    } = useSpreadsheetStore.getState();

    return {
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    };
  },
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
