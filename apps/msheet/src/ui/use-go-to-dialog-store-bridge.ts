import {
  createGoToDialogViewModel,
  goToDialogActions,
  subscribeGoToDialogViewModel,
  type GoToDialogModel,
} from "../store/go-to-dialog-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export type GoToDialogStoreBridge = GoToDialogModel;

export function useGoToDialogStoreBridge(): GoToDialogStoreBridge {
  const viewModel = useFocusedExternalModel(
    subscribeGoToDialogViewModel,
    createGoToDialogViewModel,
  );

  return {
    actions: goToDialogActions,
    viewModel,
  };
}
