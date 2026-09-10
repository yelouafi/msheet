import {useUiStrings} from "./ui-i18n";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {UnhideSheetDialogView, type UnhideSheetDialogViewProps} from "./UnhideSheetDialogView";

/** Legacy shell subscription; reusable dialog presentation takes explicit host props. */
export function UnhideSheetDialog(props: Omit<UnhideSheetDialogViewProps, "displayLanguage" | "onReturnFocus">) {
  const {displayLanguage} = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  return <UnhideSheetDialogView {...props} displayLanguage={displayLanguage} onReturnFocus={returnFocusToGrid} />;
}
