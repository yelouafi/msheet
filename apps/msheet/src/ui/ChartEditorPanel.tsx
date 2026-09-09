import type {ComponentProps} from "react";
import {ChartEditorPanelView} from "./ChartEditorPanelView";
import {useChartEditorSelectionSnapshot} from "./use-chart-editor-model";
import {useGridFocusReturn} from "./use-grid-focus-return";
import {useUiStrings} from "./ui-i18n";
import {captureSpreadsheetSelection, restoreSpreadsheetSelection} from "./spreadsheet-selection-bridge";
const selectionService = {capture: captureSpreadsheetSelection, restore: restoreSpreadsheetSelection};
export function ChartEditorPanel(props: Pick<ComponentProps<typeof ChartEditorPanelView>, "model" | "onCollapse">) {
  const selection = useChartEditorSelectionSnapshot(true), returnFocusToGrid = useGridFocusReturn(), {displayLanguage} = useUiStrings();
  return <ChartEditorPanelView {...props} selection={selection} selectionService={selectionService}
    displayLanguage={displayLanguage} returnFocusToGrid={returnFocusToGrid} />;
}
