import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetGoToCommand,
  SpreadsheetGoToDialogViewModel,
  SpreadsheetGoToResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export interface GoToDialogActions {
  dispatchCommand: (command: SpreadsheetGoToCommand) => SpreadsheetGoToResult;
}

export interface GoToDialogModel {
  actions: GoToDialogActions;
  viewModel: SpreadsheetGoToDialogViewModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getGoToDialogViewModel(): SpreadsheetGoToDialogViewModel {
  return getSession().getGoToDialogViewModel();
}

export function useGoToDialogModel(): GoToDialogModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getGoToDialogViewModel,
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetGoToCommand) => getSession().dispatchGoToCommand(command),
    [],
  );
  const actions = useMemo<GoToDialogActions>(() => ({
    dispatchCommand,
  }), [dispatchCommand]);

  return {
    actions,
    viewModel,
  };
}
