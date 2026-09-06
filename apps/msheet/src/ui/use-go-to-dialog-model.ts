import {
  useCallback,
  useMemo,
} from "react";
import type {
  WorkbookGoToCommand,
  WorkbookGoToCommandResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export interface GoToDialogActions {
  dispatchCommand: (command: WorkbookGoToCommand) => WorkbookGoToCommandResult;
}

export interface GoToDialogReadModel {readonly namedRangeNames: readonly string[]; readonly recentTargets: readonly string[]}

export interface GoToDialogModel {
  actions: GoToDialogActions;
  viewModel: GoToDialogReadModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getGoToDialogViewModel(): GoToDialogReadModel {
  return getSession().goTo.getDialogModel();
}

export function useGoToDialogModel(): GoToDialogModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getGoToDialogViewModel,
  );
  const dispatchCommand = useCallback(
    (command: WorkbookGoToCommand) => getSession().goTo.dispatch(command),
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
