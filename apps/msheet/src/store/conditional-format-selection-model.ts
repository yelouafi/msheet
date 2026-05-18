import type {
  SelectionRange,
} from "@msheet/session";
import { session } from "./spreadsheet-runtime";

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

export function createConditionalFormatSelectionModel(
  rangeSeparator: string,
): ConditionalFormatSelectionModel {
  const getSelectionViewModel = () => session.getConditionalFormatSelectionViewModel(rangeSeparator);

  return {
    getActiveSheetId: () => getSelectionViewModel().activeSheetId,
    getCurrentSelectionRanges: () => getSelectionViewModel().selectionRanges,
    getCurrentSelectionRangeText: () => getSelectionViewModel().selectionRangeText,
    getRulesMenuAvailability: () => getSelectionViewModel().rulesMenuAvailability,
    subscribeSelectionRanges: (listener) => {
      let previous = getSelectionViewModel();

      return session.subscribe(() => {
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
