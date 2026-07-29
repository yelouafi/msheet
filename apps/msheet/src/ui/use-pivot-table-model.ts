import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetCreatePivotTableCommand,
  SpreadsheetCreatePivotTableResult,
  SpreadsheetPivotTableCommand,
  SpreadsheetPivotTableCommandResult,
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
  dispatchCommand(
    command: SpreadsheetPivotTableCommand,
  ): SpreadsheetPivotTableCommandResult;
  dispatchFieldCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): SpreadsheetPivotTableFieldCommandResult;
  selectGridHeader(coord: { row: number; col: number }): void;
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
  const dispatchCommand = useCallback(
    (command: SpreadsheetPivotTableCommand) =>
      getSession().pivotTables.dispatchCommand(command),
    [],
  );
  const selectGridHeader = useCallback((coord: {
    row: number;
    col: number;
  }) => {
    const { interaction } = getSpreadsheetSessionRuntimeBinding();
    interaction.pointerDownOnCell(coord);
    interaction.pointerUp();
    interaction.focusGrid();
  }, []);
  const actions = useMemo<PivotTableFieldListActions>(() => ({
    dispatchCommand,
    dispatchFieldCommand,
    selectGridHeader,
  }), [dispatchCommand, dispatchFieldCommand, selectGridHeader]);

  return { actions, viewModel };
}
