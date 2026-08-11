import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetMoveCopySheetReadModel,
  SpreadsheetSheetTabCommand,
  SpreadsheetSheetTabsViewModel,
  SpreadsheetSheetVisibilityReadModel,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import {
  useFocusedExternalModel,
} from "./use-focused-external-model";

export interface SheetTabsActions {
  dispatchCommand: (command: SpreadsheetSheetTabCommand) => boolean;
  getMoveCopyModel: (sheetId: string) => SpreadsheetMoveCopySheetReadModel | null;
}

export interface SheetTabsModel {
  actions: SheetTabsActions;
  visibilityModel: SpreadsheetSheetVisibilityReadModel;
  viewModel: SpreadsheetSheetTabsViewModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getSheetTabsViewModel(): SpreadsheetSheetTabsViewModel {
  return getSession().sheets.getTabsModel();
}

function getSheetVisibilityReadModel(): SpreadsheetSheetVisibilityReadModel {
  return getSession().sheets.getVisibilityModel();
}

export function useSheetTabsModel(): SheetTabsModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSheetTabsViewModel,
  );
  const visibilityModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSheetVisibilityReadModel,
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetTabCommand) => getSession().sheets.dispatch(command),
    [],
  );
  const getMoveCopyModel = useCallback(
    (sheetId: string) => getSession().sheets.getMoveCopyModel(sheetId),
    [],
  );
  const actions = useMemo<SheetTabsActions>(() => ({
    dispatchCommand,
    getMoveCopyModel,
  }), [dispatchCommand, getMoveCopyModel]);

  return {
    actions,
    visibilityModel,
    viewModel,
  };
}
