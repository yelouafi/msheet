import {
  useMemo,
} from "react";
import type {
  SpreadsheetToolbarBorderCommand,
  SpreadsheetToolbarFormattingCommand,
  SpreadsheetToolbarFormattingModel as SpreadsheetToolbarFormattingViewModel,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";
import { useGridFocusReturn } from "./use-grid-focus-return";

export interface ToolbarFormattingActions {
  dispatchCommand: (command: SpreadsheetToolbarFormattingCommand) => boolean;
  rememberCustomColor: (color: string) => void;
}

export interface ToolbarBorderActions {
  dispatchCommand: (command: SpreadsheetToolbarBorderCommand) => boolean;
}

export interface ToolbarFormattingModel {
  actions: {
    border: ToolbarBorderActions;
    formatting: ToolbarFormattingActions;
  };
  viewModel: SpreadsheetToolbarFormattingViewModel;
}

export type ToolbarFormattingControlsModel =
  SpreadsheetToolbarFormattingViewModel["formatting"] & ToolbarFormattingActions;
export type ToolbarBorderControlsModel =
  SpreadsheetToolbarFormattingViewModel["border"] & ToolbarBorderActions;

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function createToolbarFormattingViewModel(): SpreadsheetToolbarFormattingViewModel {
  return getSession().getToolbarFormattingViewModel();
}

function rememberCustomColor(color: string): void {
  const session = getSession();
  session.rememberCustomColor(color);
  session.dismissClipboardOverlay();
}

export function useToolbarFormattingModel(): ToolbarFormattingModel {
  const returnFocusToGrid = useGridFocusReturn();
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createToolbarFormattingViewModel,
  );
  const focusedFormatting = useMemo<ToolbarFormattingActions>(() => ({
    dispatchCommand: (command) => {
      const result = getSession().dispatchToolbarFormattingCommand(command);
      if (result) returnFocusToGrid();
      return result;
    },
    rememberCustomColor,
  }), [returnFocusToGrid]);
  const focusedBorder = useMemo<ToolbarBorderActions>(() => ({
    dispatchCommand: (command) => {
      const result = getSession().dispatchToolbarBorderCommand(command);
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
