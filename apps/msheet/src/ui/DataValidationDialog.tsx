import {useDataValidationDialogModel} from "./use-data-validation-dialog-model";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {DataValidationDialogView} from "./DataValidationDialogView";

export function DataValidationDialog({onClose}: {onClose: () => void}) {
  const {actions, viewModel, displayLanguage} = useDataValidationDialogModel();
  const returnFocusToGrid = useGridFocusReturn();
  return <DataValidationDialogView actions={actions} viewModel={viewModel} displayLanguage={displayLanguage}
    onClose={onClose} returnFocusToGrid={returnFocusToGrid} />;
}
