import {
  createFindDialogModel,
  type FindDialogModel,
} from "../store/find-dialog-model";

export type FindDialogStoreBridge = FindDialogModel;

export function useFindDialogStoreBridge(): FindDialogStoreBridge {
  return createFindDialogModel();
}
