import {NamedRangeManagerView} from "./NamedRangeManagerView";
import {useNamedRangeManagerModel} from "./use-named-range-manager-model";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {useUiStrings} from "./ui-i18n";

export function NamedRangeManagerDialog({onClose}: {onClose: () => void}) {
  const model = useNamedRangeManagerModel(), returnFocusToGrid = useGridFocusReturn(), {t} = useUiStrings();
  return <NamedRangeManagerView model={model} returnFocusToGrid={returnFocusToGrid} onClose={onClose} t={t} />;
}
