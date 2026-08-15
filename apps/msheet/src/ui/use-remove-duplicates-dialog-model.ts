import { useCallback } from "react";
import type {
  SpreadsheetRemoveDuplicatesDialogInput,
  SpreadsheetRemoveDuplicatesDialogReadModel,
  SpreadsheetRemoveDuplicatesResult,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export function getInitialRemoveDuplicatesDialogModel(): SpreadsheetRemoveDuplicatesDialogReadModel {
  return getSpreadsheetSessionRuntimeBinding().session.removeDuplicates.getDialogReadModel();
}

export function useRemoveDuplicatesDialogModel(
  draft: SpreadsheetRemoveDuplicatesDialogInput,
) {
  const getReadModel = useCallback(() => (
    getSpreadsheetSessionRuntimeBinding().session.removeDuplicates.getDialogReadModel(draft)
  ), [draft.columnIndexes, draft.hasHeaders]);
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getReadModel,
  );
  const dispatchCommand = useCallback((): SpreadsheetRemoveDuplicatesResult => (
    viewModel.command
      ? getSpreadsheetSessionRuntimeBinding().session.removeDuplicates.execute(viewModel.command)
      : {
          code: viewModel.errorCode ?? "invalidSelection",
          ok: false,
          removedRowCount: 0,
          uniqueRowCount: 0,
        }
  ), [viewModel]);

  return {
    actions: { dispatchCommand },
    viewModel,
  };
}
