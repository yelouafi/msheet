import {
  createCreateTableDialogModel,
  type CreateTableDialogModel,
} from "../store/create-table-dialog-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export type CreateTableDialogStoreBridge = CreateTableDialogModel;

export function useCreateTableDialogStoreBridge(): CreateTableDialogStoreBridge {
  useSpreadsheetStore();

  return createCreateTableDialogModel();
}
