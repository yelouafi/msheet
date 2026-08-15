import { useCallback } from "react";
import type {
  SpreadsheetFillSeriesCommand,
  SpreadsheetFillSeriesDialogReadModel,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

function getReadModel(): SpreadsheetFillSeriesDialogReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.fill.getSeriesDialogReadModel();
}

export function useFillSeriesDialogModel() {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getReadModel,
  );
  const dispatchCommand = useCallback((command: SpreadsheetFillSeriesCommand) => (
    getSpreadsheetSessionRuntimeBinding().session.fill.execute(command)
  ), []);

  return {
    actions: { dispatchCommand },
    viewModel,
  };
}
