import type {ComponentProps} from "react";
import {SettingsModalView} from "./SettingsModalView";
import {useGridFocusReturn} from "./use-grid-focus-return";
export function SettingsModal(props: Omit<ComponentProps<typeof SettingsModalView>, "returnFocusToGrid">) {
  const returnFocusToGrid = useGridFocusReturn();
  return <SettingsModalView {...props} returnFocusToGrid={returnFocusToGrid} onSave={(settings, language) => {props.onSave(settings, language); returnFocusToGrid();}} />;
}
