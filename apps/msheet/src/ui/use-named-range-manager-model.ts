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
import {
  captureSpreadsheetSelection,
  restoreSpreadsheetSelection,
  type SpreadsheetSelectionSnapshot,
} from "./spreadsheet-selection-bridge";

export interface NamedRangeManagerModel {
  actions: {
    captureSelection: () => SpreadsheetSelectionSnapshot;
    dispatchCommand: (
      command: SpreadsheetNamedRangeCommand,
    ) => SpreadsheetNamedRangeCommandResult;
    restoreSelection: (snapshot: SpreadsheetSelectionSnapshot) => void;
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
  const captureSelection = useCallback(captureSpreadsheetSelection, []);
  const restoreSelection = useCallback(restoreSpreadsheetSelection, []);
  return {
    actions: useMemo(() => ({
      captureSelection,
      dispatchCommand,
      restoreSelection,
    }), [captureSelection, dispatchCommand, restoreSelection]),
    viewModel,
  };
}
