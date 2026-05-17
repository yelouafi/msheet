import { getCreateTableRangeLabel } from "../store/create-table-dialog-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useCreateTableDialogStoreBridge() {
  return {
    getInitialRangeLabel: getCreateTableRangeLabel,
    createTableFromReference: useSpreadsheetStore((state) => state.createTableFromReference),
  };
}
