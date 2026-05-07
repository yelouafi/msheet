import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useCreateTableDialogStoreBridge() {
  return {
    getInitialRangeLabel: useSpreadsheetStore((state) => state.getCreateTableRangeLabel),
    createTableFromReference: useSpreadsheetStore((state) => state.createTableFromReference),
  };
}
