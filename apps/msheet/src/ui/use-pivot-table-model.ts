import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetCreatePivotTableCommand,
  SpreadsheetCreatePivotTableResult,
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

export function usePivotTableFieldListModel():
  SpreadsheetPivotTableFieldListReadModel | null {
  return useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSession().pivotTables.getFieldListReadModel(),
  );
}
