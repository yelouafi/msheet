import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetCreateTableCommand,
  SpreadsheetCreateTableResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export interface CreateTableDialogViewModel {
  initialRangeLabel: string;
}

export interface CreateTableDialogActions {
  dispatchCommand: (command: SpreadsheetCreateTableCommand) => SpreadsheetCreateTableResult;
}

export interface CreateTableDialogModel {
  actions: CreateTableDialogActions;
  viewModel: CreateTableDialogViewModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function createCreateTableDialogViewModel(): CreateTableDialogViewModel {
  return {
    initialRangeLabel: getSession().getCreateTableRangeLabel(),
  };
}

export function useCreateTableDialogModel(): CreateTableDialogModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createCreateTableDialogViewModel,
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetCreateTableCommand) => getSession().dispatchCreateTableCommand(command),
    [],
  );
  const actions = useMemo<CreateTableDialogActions>(() => ({
    dispatchCommand,
  }), [dispatchCommand]);

  return {
    actions,
    viewModel,
  };
}
