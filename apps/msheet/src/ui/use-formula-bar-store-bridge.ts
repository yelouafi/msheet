import { createFormulaBarModel } from "../store/formula-bar-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useFormulaBarStoreBridge() {
  useSpreadsheetStore();

  return createFormulaBarModel();
}
