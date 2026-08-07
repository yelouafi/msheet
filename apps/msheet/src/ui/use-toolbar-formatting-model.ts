import {
  useMemo,
} from "react";
import type {
  SpreadsheetCustomColorCommand,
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
  createRememberCustomColorCommand: (color: string) => SpreadsheetCustomColorCommand;
  dispatchCustomColorCommand: (command: SpreadsheetCustomColorCommand) => boolean;
  dispatchCommand: (command: SpreadsheetToolbarFormattingCommand) => boolean;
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
  return getSession().toolbar.getFormattingModel();
}

function getToolbarFormattingViewModelKey(
  model: SpreadsheetToolbarFormattingViewModel,
): string {
  const {
    activeCellLabel: _activeCellLabel,
    ...formatting
  } = model.formatting;
  return JSON.stringify({
    border: model.border,
    formatting,
  });
}

export function getToolbarCommandFormattingViewModelKey(
  model: SpreadsheetToolbarFormattingViewModel,
): string {
  const {
    activeCellData: _activeCellData,
    activeCellLabel: _activeCellLabel,
    ...formatting
  } = model.formatting;
  return JSON.stringify({
    border: model.border,
    formatting,
  });
}

function createRememberCustomColorCommand(color: string): SpreadsheetCustomColorCommand {
  return {
    kind: "rememberCustomColor",
    color,
  };
}

export function useToolbarFormattingModel(
  getViewModelKey = getToolbarFormattingViewModelKey,
): ToolbarFormattingModel {
  const returnFocusToGrid = useGridFocusReturn();
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createToolbarFormattingViewModel,
    getViewModelKey,
  );
  const focusedFormatting = useMemo<ToolbarFormattingActions>(() => ({
    createRememberCustomColorCommand,
    dispatchCustomColorCommand: (command) =>
      getSession().toolbar.dispatchCustomColorCommand(command),
    dispatchCommand: (command) => {
      const result = getSession().toolbar.dispatchFormattingCommand(command);
      if (result) returnFocusToGrid();
      return result;
    },
  }), [returnFocusToGrid]);
  const focusedBorder = useMemo<ToolbarBorderActions>(() => ({
    dispatchCommand: (command) => {
      const result = getSession().toolbar.dispatchBorderCommand(command);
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
