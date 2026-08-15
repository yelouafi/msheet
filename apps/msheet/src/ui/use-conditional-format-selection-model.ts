import {
  useMemo,
} from "react";
import type {
  SelectionRange,
} from "./spreadsheet-ui-session";
import {
  getSpreadsheetSessionRuntimeBinding,
} from "../store/spreadsheet-session-runtime-binding";

export type ConditionalFormatSelectionRangesListener = (
  nextRanges: SelectionRange[],
  activeSheetId: string,
) => void;

export interface ConditionalFormatSelectionModel {
  getActiveSheetId: () => string;
  getCurrentSelectionRanges: () => SelectionRange[];
  getCurrentSelectionRangeText: () => string;
  getRulesMenuAvailability: () => {
    clearAll: boolean;
    clearSelected: boolean;
  };
  subscribeSelectionRanges: (
    listener: ConditionalFormatSelectionRangesListener,
  ) => () => void;
}

function createConditionalFormatSelectionModel(
  rangeSeparator: string,
): ConditionalFormatSelectionModel {
  const getSession = () => getSpreadsheetSessionRuntimeBinding().session;
  const getSelectionViewModel = () =>
    getSession().conditionalFormats.getSelectionViewModel(rangeSeparator);

  return {
    getActiveSheetId: () => getSelectionViewModel().activeSheetId,
    getCurrentSelectionRanges: () => getSelectionViewModel().selectionRanges,
    getCurrentSelectionRangeText: () => getSelectionViewModel().selectionRangeText,
    getRulesMenuAvailability: () => getSelectionViewModel().rulesMenuAvailability,
    subscribeSelectionRanges: (listener) => {
      let previous = getSelectionViewModel();

      return getSession().subscribe(() => {
        const next = getSelectionViewModel();
        if (
          next.selectionRanges === previous.selectionRanges
          && next.activeSheetId === previous.activeSheetId
        ) {
          return;
        }

        previous = next;
        listener(next.selectionRanges, next.activeSheetId);
      });
    },
  };
}

export function useConditionalFormatSelectionModel(
  rangeSeparator: string,
): ConditionalFormatSelectionModel {
  return useMemo(
    () => createConditionalFormatSelectionModel(rangeSeparator),
    [rangeSeparator],
  );
}
