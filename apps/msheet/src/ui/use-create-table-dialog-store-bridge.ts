import {
  createTableFromReference,
  getCreateTableRangeLabel,
} from "../store/create-table-dialog-model";

export function useCreateTableDialogStoreBridge() {
  return {
    getInitialRangeLabel: getCreateTableRangeLabel,
    createTableFromReference,
  };
}
