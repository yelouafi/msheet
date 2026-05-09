import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useFindDialogStoreBridge() {
  return {
    findAll: useSpreadsheetStore((state) => state.findAll),
    findNext: useSpreadsheetStore((state) => state.findNext),
    replaceAll: useSpreadsheetStore((state) => state.replaceAll),
    replaceNext: useSpreadsheetStore((state) => state.replaceNext),
    selectFindMatch: useSpreadsheetStore((state) => state.selectFindMatch),
  };
}
