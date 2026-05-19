import {
  useCallback,
  useMemo,
} from "react";
import type {
  SpreadsheetSheetTabCommand,
  SpreadsheetSheetTabsViewModel,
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
}

export interface SheetTabsModel {
  actions: SheetTabsActions;
  viewModel: SpreadsheetSheetTabsViewModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getSheetTabsViewModel(): SpreadsheetSheetTabsViewModel {
  return getSession().getSheetTabsViewModel();
}

export function useSheetTabsModel(): SheetTabsModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getSheetTabsViewModel,
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetSheetTabCommand) => getSession().dispatchSheetTabCommand(command),
    [],
  );
  const actions = useMemo<SheetTabsActions>(() => ({
    dispatchCommand,
  }), [dispatchCommand]);

  return {
    actions,
    viewModel,
  };
}
