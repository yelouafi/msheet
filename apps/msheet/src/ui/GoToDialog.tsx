import {GoToDialogContent, type GoToDialogProps} from "./GoToDialogView";
import {useGoToDialogModel} from "./use-go-to-dialog-model";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {useUiStrings} from "./ui-i18n";
export {GoToDialogContent} from "./GoToDialogView";
export function GoToDialog(props: GoToDialogProps) {
  const model = useGoToDialogModel(), returnFocusToGrid = useGridFocusReturn(), {displayLanguage} = useUiStrings();
  return <GoToDialogContent {...props} displayLanguage={displayLanguage} model={model} returnFocusToGrid={returnFocusToGrid} />;
}
