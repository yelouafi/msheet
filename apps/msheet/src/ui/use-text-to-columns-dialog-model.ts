import { useCallback } from "react";
import type {
  SpreadsheetTextToColumnsDialogInput,
  SpreadsheetTextToColumnsDialogReadModel,
  SpreadsheetTextToColumnsResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export function getInitialTextToColumnsDialogModel(): SpreadsheetTextToColumnsDialogReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.textToColumns.getDialogReadModel();
}

export function useTextToColumnsDialogModel(
  draft: SpreadsheetTextToColumnsDialogInput,
) {
  const getReadModel = useCallback(() => (
    getSpreadsheetSessionRuntimeBinding().session.textToColumns.getDialogReadModel(draft)
  ), [
    draft.allowOverwrite,
    draft.delimiter,
    draft.destination.anchor,
    draft.destination.sheetId,
    draft.quote,
  ]);
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getReadModel,
  );
  const dispatchCommand = useCallback((): SpreadsheetTextToColumnsResult => (
    viewModel.command
      ? getSpreadsheetSessionRuntimeBinding().session.textToColumns.execute(viewModel.command)
      : {
          changedCellCount: 0,
          code: viewModel.errorCode ?? "invalidSelection",
          ok: false,
          overwriteCount: viewModel.overwriteCount,
        }
  ), [viewModel]);

  return {
    actions: { dispatchCommand },
    viewModel,
  };
}
