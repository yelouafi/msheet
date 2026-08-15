import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useShowFormulas(): boolean {
  return useSpreadsheetStore((state) => state.showFormulas);
}
