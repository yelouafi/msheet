import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useFormulaBarVisibility(): boolean {
  return useSpreadsheetStore((state) => state.showFormulaBar);
}
