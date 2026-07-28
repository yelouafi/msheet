import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetCreatePivotTableCommand,
  SpreadsheetCreatePivotTableResult,
  SpreadsheetPivotTableFieldCommand,
  SpreadsheetPivotTableFieldCommandResult,
  SpreadsheetPivotTableFieldListReadModel,
  SpreadsheetPivotTableInsertReadModel,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export interface PivotTableInsertActions {
  dispatchCreateCommand(
    command: SpreadsheetCreatePivotTableCommand,
  ): SpreadsheetCreatePivotTableResult;
}

export interface PivotTableInsertModel {
  actions: PivotTableInsertActions;
  viewModel: SpreadsheetPivotTableInsertReadModel;
}

export interface PivotTableFieldListActions {
  dispatchFieldCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
}

export interface PivotTableFieldListModel {
  actions: PivotTableFieldListActions;
  viewModel: SpreadsheetPivotTableFieldListReadModel | null;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

export function usePivotTableInsertModel(): PivotTableInsertModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSession().pivotTables.getInsertReadModel(),
  );
  const dispatchCreateCommand = useCallback(
    (command: SpreadsheetCreatePivotTableCommand) =>
      getSession().pivotTables.dispatchCreateCommand(command),
    [],
  );
  const actions = useMemo<PivotTableInsertActions>(() => ({
    dispatchCreateCommand,
  }), [dispatchCreateCommand]);

  return { actions, viewModel };
}

export function usePivotTableFieldListModel(): PivotTableFieldListModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSession().pivotTables.getFieldListReadModel(),
  );
  const dispatchFieldCommand = useCallback(
    (command: SpreadsheetPivotTableFieldCommand) =>
      getSession().pivotTables.dispatchFieldCommand(command),
    [],
  );
  const actions = useMemo<PivotTableFieldListActions>(() => ({
    dispatchFieldCommand,
  }), [dispatchFieldCommand]);

  return { actions, viewModel };
}
