import { useCallback, useMemo } from "react";
import type {
  SelectionRange,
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
    captureSelection: () => NamedRangeSelectionSnapshot;
    dispatchCommand: (
      command: SpreadsheetNamedRangeCommand,
    ) => SpreadsheetNamedRangeCommandResult;
    restoreSelection: (snapshot: NamedRangeSelectionSnapshot) => void;
  };
  viewModel: SpreadsheetNamedRangeManagerReadModel;
}

export interface NamedRangeSelectionSnapshot {
  ranges: SelectionRange[];
  sheetId: string;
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
  const captureSelection = useCallback((): NamedRangeSelectionSnapshot => {
    const state = getSession().getState();
    return {
      sheetId: state.activeSheetId,
      ranges: state.selection.ranges.map((range) => ({
        start: { ...range.start },
        end: { ...range.end },
      })),
    };
  }, []);
  const restoreSelection = useCallback((snapshot: NamedRangeSelectionSnapshot) => {
    const session = getSession();
    if (session.getState().activeSheetId !== snapshot.sheetId) {
      session.sheets.setActiveSheet(snapshot.sheetId);
    }
    const [firstRange, ...additionalRanges] = snapshot.ranges;
    if (!firstRange) return;
    session.selection.setRange(firstRange.start, firstRange.end);
    for (const range of additionalRanges) {
      session.selection.addRange(range.start, range.end);
    }
  }, []);
  return {
    actions: useMemo(() => ({
      captureSelection,
      dispatchCommand,
      restoreSelection,
    }), [captureSelection, dispatchCommand, restoreSelection]),
    viewModel,
  };
}
