import {
  createGoToDialogModel,
  type GoToDialogModel,
} from "../store/go-to-dialog-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export type GoToDialogStoreBridge = GoToDialogModel;

export function useGoToDialogStoreBridge(): GoToDialogStoreBridge {
  useSpreadsheetStore();

  return createGoToDialogModel();
}
