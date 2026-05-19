import {
  useMemo,
} from "react";
import type {
  ToolbarBorderActions,
  ToolbarBorderViewModel,
  ToolbarFormattingActions,
  ToolbarFormattingModel,
  ToolbarFormattingViewModel,
} from "../store/toolbar-formatting-model";
import {
  createToolbarFormattingViewModel,
  subscribeToolbarFormattingViewModel,
  toolbarFormattingActions,
} from "../store/toolbar-formatting-model";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export type ToolbarFormattingStoreBridge = ToolbarFormattingModel;
export type ToolbarFormattingControlsModel =
  ToolbarFormattingViewModel & ToolbarFormattingActions;
export type ToolbarBorderControlsModel =
  ToolbarBorderViewModel & ToolbarBorderActions;

export function useToolbarFormattingStoreBridge(): ToolbarFormattingStoreBridge {
  const returnFocusToGrid = useGridFocusReturn();
  const viewModel = useFocusedExternalModel(
    subscribeToolbarFormattingViewModel,
    createToolbarFormattingViewModel,
  );
  const focusedFormatting = useMemo<ToolbarFormattingActions>(() => ({
    ...toolbarFormattingActions.formatting,
    dispatchCommand: (command) => {
      const result = toolbarFormattingActions.formatting.dispatchCommand(command);
      if (result) returnFocusToGrid();
      return result;
    },
  }), [returnFocusToGrid]);
  const focusedBorder = useMemo<ToolbarBorderActions>(() => ({
    ...toolbarFormattingActions.border,
    dispatchCommand: (command) => {
      const result = toolbarFormattingActions.border.dispatchCommand(command);
      if (result && command.kind === "applyBorderPreset") returnFocusToGrid();
      return result;
    },
  }), [returnFocusToGrid]);

  return {
    actions: {
      border: focusedBorder,
      formatting: focusedFormatting,
    },
    viewModel,
  };
}
