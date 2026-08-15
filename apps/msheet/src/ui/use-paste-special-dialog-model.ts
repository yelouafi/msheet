import { useCallback } from "react";
import type {
  SpreadsheetPasteSpecialOptions,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export function usePasteSpecialDialogModel(
  draft: SpreadsheetPasteSpecialOptions,
) {
  const getReadModel = useCallback(() => (
    getSpreadsheetSessionRuntimeBinding()
      .session.clipboard.getPasteSpecialDialogReadModel(draft)
  ), [draft.mode, draft.operation, draft.skipBlanks, draft.transpose]);
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getReadModel,
  );
  const dispatchCommand = useCallback(() => (
    getSpreadsheetSessionRuntimeBinding().session.clipboard.execute(viewModel.command)
  ), [viewModel.command]);

  return {
    actions: { dispatchCommand },
    viewModel,
  };
}
