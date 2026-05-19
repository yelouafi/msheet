import {
  createCreateTableDialogViewModel,
  createTableDialogActions,
  subscribeCreateTableDialogViewModel,
  type CreateTableDialogModel,
} from "../store/create-table-dialog-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export type CreateTableDialogStoreBridge = CreateTableDialogModel;

export function useCreateTableDialogStoreBridge(): CreateTableDialogStoreBridge {
  const viewModel = useFocusedExternalModel(
    subscribeCreateTableDialogViewModel,
    createCreateTableDialogViewModel,
  );

  return {
    actions: createTableDialogActions,
    viewModel,
  };
}
