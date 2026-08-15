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
  SpreadsheetPivotChartInsertReadModel,
  SpreadsheetPivotSlicerInsertReadModel,
  SpreadsheetPivotTimelineInsertReadModel,
  SpreadsheetSheetObjectCommand,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  createGridRendererLayoutFromSession,
  withGridSuggestedSheetObjectPlacement,
} from "./spreadsheet-ui-renderer";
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
  ): Promise<SpreadsheetPivotTableCommandResult>;
  dispatchFieldCommand(
    command: SpreadsheetPivotTableFieldCommand,
  ): Promise<SpreadsheetPivotTableFieldCommandResult>;
}

export interface PivotTableFieldListModel {
  actions: PivotTableFieldListActions;
  viewModel: SpreadsheetPivotTableFieldListReadModel | null;
}

export interface PivotSlicerInsertModel {
  dispatchCommand(command: SpreadsheetSheetObjectCommand): boolean;
  viewModel: SpreadsheetPivotSlicerInsertReadModel | null;
}

export interface PivotChartInsertModel {
  dispatchCommand(command: SpreadsheetSheetObjectCommand): boolean;
  viewModel: SpreadsheetPivotChartInsertReadModel | null;
}

export interface PivotTimelineInsertModel {
  dispatchCommand(command: SpreadsheetSheetObjectCommand): boolean;
  viewModel: SpreadsheetPivotTimelineInsertReadModel | null;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function dispatchPivotObjectInsertCommand(
  command: SpreadsheetSheetObjectCommand,
): boolean {
  const session = getSession();
  return session.sheetObjects.dispatchCommand(
    withGridSuggestedSheetObjectPlacement(
      command,
      createGridRendererLayoutFromSession(session),
      session.sheetObjects.getReadModel().objects,
    ),
  );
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
      getSession().pivotTables.dispatchFieldCommandAsync(command),
    [],
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetPivotTableCommand) =>
      getSession().pivotTables.dispatchCommandAsync(command),
    [],
  );
  const actions = useMemo<PivotTableFieldListActions>(() => ({
    dispatchCommand,
    dispatchFieldCommand,
  }), [dispatchCommand, dispatchFieldCommand]);

  return { actions, viewModel };
}

export function usePivotSlicerInsertModel(): PivotSlicerInsertModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSession().sheetObjects.getPivotSlicerInsertReadModel(),
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetObjectCommand) =>
      dispatchPivotObjectInsertCommand(command),
    [],
  );

  return { dispatchCommand, viewModel };
}

export function usePivotChartInsertModel(): PivotChartInsertModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSession().sheetObjects.getPivotChartInsertReadModel(),
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetObjectCommand) =>
      dispatchPivotObjectInsertCommand(command),
    [],
  );

  return { dispatchCommand, viewModel };
}

export function usePivotTimelineInsertModel(): PivotTimelineInsertModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    () => getSession().sheetObjects.getPivotTimelineInsertReadModel(),
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetObjectCommand) =>
      dispatchPivotObjectInsertCommand(command),
    [],
  );

  return { dispatchCommand, viewModel };
}
