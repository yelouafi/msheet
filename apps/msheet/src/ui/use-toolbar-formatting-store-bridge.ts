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
    dispatchCommand: (command) => {
      const result = model.actions.formatting.dispatchCommand(command);
      if (result) returnFocusToGrid();
      return result;
    },
  };
  const focusedBorder: ToolbarBorderActions = {
    ...model.actions.border,
    dispatchCommand: (command) => {
      const result = model.actions.border.dispatchCommand(command);
      if (result && command.kind === "applyBorderPreset") returnFocusToGrid();
      return result;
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
