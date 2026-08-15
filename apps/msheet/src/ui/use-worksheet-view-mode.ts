import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useWorksheetViewMode() {
  return useSpreadsheetStore((state) => state.worksheetViewMode);
}
