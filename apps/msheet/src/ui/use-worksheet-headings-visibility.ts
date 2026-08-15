import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useWorksheetHeadingsVisibility(): boolean {
  return useSpreadsheetStore((state) => state.showHeadings);
}
