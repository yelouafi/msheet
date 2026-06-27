import {
  useCallback,
  useMemo,
} from "react";
import type {
  ChartSourceOrientation,
  SpreadsheetChartEditorReadModel,
  SpreadsheetSheetObjectCommand,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export interface ChartEditorActions {
  close: () => boolean;
  dispatchCommand: (command: SpreadsheetSheetObjectCommand) => boolean;
  setLegendVisible: (objectId: string, visible: boolean) => boolean;
  setSourceOrientation: (objectId: string, orientation: ChartSourceOrientation) => boolean;
  setTitle: (objectId: string, title: string) => boolean;
}

export interface ChartEditorModel {
  actions: ChartEditorActions;
  viewModel: SpreadsheetChartEditorReadModel | null;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function createChartEditorReadModel(): SpreadsheetChartEditorReadModel | null {
  return getSession().sheetObjects.getChartEditorReadModel();
}

export function useChartEditorModel(): ChartEditorModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    createChartEditorReadModel,
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetObjectCommand) => getSession().sheetObjects.dispatchCommand(command),
    [],
  );
  const close = useCallback(
    () => dispatchCommand({ kind: "selectSheetObject", objectId: null }),
    [dispatchCommand],
  );
  const setTitle = useCallback(
    (objectId: string, title: string) => dispatchCommand({
      kind: "setChartTitle",
      objectId,
      title,
    }),
    [dispatchCommand],
  );
  const setLegendVisible = useCallback(
    (objectId: string, visible: boolean) => dispatchCommand({
      kind: "setChartLegendVisible",
      objectId,
      visible,
    }),
    [dispatchCommand],
  );
  const setSourceOrientation = useCallback(
    (objectId: string, orientation: ChartSourceOrientation) => dispatchCommand({
      kind: "setChartSourceOrientation",
      objectId,
      orientation,
    }),
    [dispatchCommand],
  );
  const actions = useMemo<ChartEditorActions>(() => ({
    close,
    dispatchCommand,
    setLegendVisible,
    setSourceOrientation,
    setTitle,
  }), [
    close,
    dispatchCommand,
    setLegendVisible,
    setSourceOrientation,
    setTitle,
  ]);

  return {
    actions,
    viewModel,
  };
}
