import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useFindDialogStoreBridge() {
  return {
    findAll: useSpreadsheetStore((state) => state.findAll),
    findNext: useSpreadsheetStore((state) => state.findNext),
    goTo: useSpreadsheetStore((state) => state.goTo),
  };
}
