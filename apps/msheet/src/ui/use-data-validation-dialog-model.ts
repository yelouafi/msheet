import { useMemo } from "react";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import type {
  SpreadsheetDataValidationCommand,
  SpreadsheetDataValidationCommandResult,
  SpreadsheetDataValidationSelectionReadModel,
} from "./spreadsheet-ui-session";
import { useFocusedExternalModel } from "./use-focused-external-model";

export interface DataValidationDialogViewModel extends SpreadsheetDataValidationSelectionReadModel {}

export interface DataValidationDialogActions {
  dispatchCommand: (command: SpreadsheetDataValidationCommand) => SpreadsheetDataValidationCommandResult;
}

function getViewModel(): DataValidationDialogViewModel {
  return getSpreadsheetSessionRuntimeBinding().session.dataValidation.getSelectionViewModel(";");
}

export function useDataValidationDialogModel(): {
  actions: DataValidationDialogActions;
  viewModel: DataValidationDialogViewModel;
} {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getViewModel,
  );
  const actions = useMemo<DataValidationDialogActions>(() => ({
    dispatchCommand: (command) => (
      getSpreadsheetSessionRuntimeBinding().session.dataValidation.dispatchCommand(command)
    ),
  }), []);
  return { actions, viewModel };
}

