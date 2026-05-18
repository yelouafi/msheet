import { createCellEditorModel } from "../store/cell-editor-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useCellEditorStoreBridge() {
  useSpreadsheetStore();

  return createCellEditorModel();
}
