import {FindDialogContent, type FindDialogProps} from "./FindDialogView";
import {useFindDialogModel} from "./use-find-dialog-model";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {useUiStrings} from "./ui-i18n";
export {FindDialogContent, errorCodeToMessageKey} from "./FindDialogView";

export function FindDialog(props: FindDialogProps) {
  const model = useFindDialogModel(), returnFocusToGrid = useGridFocusReturn();
  const {displayLanguage} = useUiStrings();
  return <FindDialogContent {...props} displayLanguage={displayLanguage} model={model} returnFocusToGrid={returnFocusToGrid} />;
}
