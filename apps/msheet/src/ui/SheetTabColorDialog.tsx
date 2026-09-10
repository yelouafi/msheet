import {useUiStrings} from "./ui-i18n";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {SheetTabColorDialogView, type SheetTabColorDialogViewProps} from "./SheetTabColorDialogView";

/** Legacy shell subscription; reusable dialog presentation takes explicit host props. */
export function SheetTabColorDialog(props: Omit<SheetTabColorDialogViewProps, "displayLanguage" | "onReturnFocus">) {
  const {displayLanguage} = useUiStrings();
  const returnFocusToGrid = useGridFocusReturn();
  return <SheetTabColorDialogView {...props} displayLanguage={displayLanguage} onReturnFocus={returnFocusToGrid} />;
}
