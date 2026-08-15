import { useCallback, useMemo } from "react";
import type {
  SpreadsheetNamedRangeCommand,
  SpreadsheetNamedRangeCommandResult,
  SpreadsheetNamedRangeManagerReadModel,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
  subscribeSpreadsheetSessionRuntimeInvalidation,
} from "../store/spreadsheet-session-runtime-binding";
import { useFocusedExternalModel } from "./use-focused-external-model";

export interface NamedRangeManagerModel {
  actions: {
    dispatchCommand: (
      command: SpreadsheetNamedRangeCommand,
    ) => SpreadsheetNamedRangeCommandResult;
  };
  viewModel: SpreadsheetNamedRangeManagerReadModel;
}

function getSession() {
  return getSpreadsheetSessionRuntimeBinding().session;
}

function getReadModel(): SpreadsheetNamedRangeManagerReadModel {
  return getSession().namedRanges.getReadModel();
}

export function useNamedRangeManagerModel(): NamedRangeManagerModel {
  const viewModel = useFocusedExternalModel(
    subscribeSpreadsheetSessionRuntimeInvalidation,
    getReadModel,
  );
  const dispatchCommand = useCallback(
    (command: SpreadsheetNamedRangeCommand) => getSession().namedRanges.dispatch(command),
    [],
  );
  return {
    actions: useMemo(() => ({ dispatchCommand }), [dispatchCommand]),
    viewModel,
  };
}
