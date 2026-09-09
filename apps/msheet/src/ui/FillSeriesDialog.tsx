import {useUiStrings} from "./ui-i18n";
import {useCallback} from "react";
import {FillSeriesDialogView} from "./FillSeriesDialogView";
import {useFillSeriesDialogModel} from "./use-fill-series-dialog-model";
import {useGridFocusReturn} from "./use-grid-focus-return";

export function FillSeriesDialog({onClose}: {onClose: () => void}) {
  const {displayLanguage} = useUiStrings();
  const {actions, viewModel} = useFillSeriesDialogModel();
  const returnFocusToGrid = useGridFocusReturn();
  const close = useCallback(() => {onClose(); returnFocusToGrid();}, [onClose, returnFocusToGrid]);
  return <FillSeriesDialogView displayLanguage={displayLanguage} viewModel={viewModel} onClose={close}
    onSubmit={options => actions.dispatchCommand({...options, kind: "fillSeries"})} />;
}
