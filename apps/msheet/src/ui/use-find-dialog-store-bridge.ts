import {
  findAll,
  findNext,
  replaceAll,
  replaceMatch,
  replaceNext,
  selectFindMatch,
} from "../store/find-dialog-model";

export function useFindDialogStoreBridge() {
  return {
    findAll,
    findNext,
    replaceAll,
    replaceMatch,
    replaceNext,
    selectFindMatch,
  };
}
