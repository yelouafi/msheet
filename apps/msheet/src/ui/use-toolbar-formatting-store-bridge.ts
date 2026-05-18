import type {
  ToolbarBorderActions,
  ToolbarBorderViewModel,
  ToolbarFormattingActions,
  ToolbarFormattingModel,
  ToolbarFormattingViewModel,
} from "../store/toolbar-formatting-model";
import { createToolbarFormattingModel } from "../store/toolbar-formatting-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import { useGridFocusReturn } from "./use-grid-focus-return";

export type ToolbarFormattingStoreBridge = ToolbarFormattingModel;
export type ToolbarFormattingControlsModel =
  ToolbarFormattingViewModel & ToolbarFormattingActions;
export type ToolbarBorderControlsModel =
  ToolbarBorderViewModel & ToolbarBorderActions;

export function useToolbarFormattingStoreBridge(): ToolbarFormattingStoreBridge {
  useSpreadsheetStore();

  const returnFocusToGrid = useGridFocusReturn();
  const model = createToolbarFormattingModel();
  const focusedFormatting: ToolbarFormattingActions = {
    ...model.actions.formatting,
    formatSelectedCells: (format) => {
      model.actions.formatting.formatSelectedCells(format);
      returnFocusToGrid();
    },
  };
  const focusedBorder: ToolbarBorderActions = {
    ...model.actions.border,
    applyBorderPreset: (preset) => {
      model.actions.border.applyBorderPreset(preset);
      returnFocusToGrid();
    },
  };

  return {
    actions: {
      border: focusedBorder,
      formatting: focusedFormatting,
    },
    viewModel: model.viewModel,
  };
}
