import type { SpreadsheetStore } from "../store/spreadsheet-store-types";
import type { SelectGridRendererStoreAdapterInput } from "./grid-renderer-store-adapter";

export type GridRendererStoreInput = Omit<
  SelectGridRendererStoreAdapterInput,
  "cellFormulaRefs" | "spillAnchor"
>;

export interface GridRendererStoreSelectorState {
  activeSheetId: SpreadsheetStore["activeSheetId"];
  clipboard: SpreadsheetStore["clipboard"];
  clipboardMode: SpreadsheetStore["clipboardMode"];
  conditionalFormatInputRefs: SpreadsheetStore["conditionalFormatInputRefs"];
  dateOrderPreference: SpreadsheetStore["dateOrderPreference"];
  decimalSeparator: SpreadsheetStore["decimalSeparator"];
  editingCell: SpreadsheetStore["editingCell"];
  editingSheetId: SpreadsheetStore["editingSheetId"];
  functionLanguage: SpreadsheetStore["functionLanguage"];
  locale: SpreadsheetStore["locale"];
  selection: SpreadsheetStore["selection"];
  sheets: SpreadsheetStore["sheets"];
  showClipboardOverlay: SpreadsheetStore["showClipboardOverlay"];
  tables: SpreadsheetStore["tables"];
  thousandsSeparator: SpreadsheetStore["thousandsSeparator"];
}

export function selectGridRendererStoreInput(
  state: GridRendererStoreSelectorState,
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
