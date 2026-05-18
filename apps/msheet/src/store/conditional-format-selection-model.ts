import type {
  ConditionalFormatRule,
  SelectionRange,
} from "@msheet/session";
import {
  conditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges,
} from "./conditional-format-helpers";
import { useSpreadsheetStore } from "./spreadsheet-store";

export type ConditionalFormatSelectionRangesListener = (
  nextRanges: SelectionRange[],
  activeSheetId: string,
) => void;

interface RulesMenuSnapshot {
  currentRules: ConditionalFormatRule[];
  selectionRanges: SelectionRange[];
}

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

function getRulesMenuSnapshot(): RulesMenuSnapshot {
  const state = useSpreadsheetStore.getState();

  return {
    currentRules: state.sheets[state.activeSheetId]?.conditionalFormats ?? [],
    selectionRanges: state.selection.ranges,
  };
}

export function createConditionalFormatSelectionModel(
  rangeSeparator: string,
): ConditionalFormatSelectionModel {
  const getActiveSheetId = () => useSpreadsheetStore.getState().activeSheetId;
  const getCurrentSelectionRanges = () => useSpreadsheetStore.getState().selection.ranges;

  return {
    getActiveSheetId,
    getCurrentSelectionRanges,
    getCurrentSelectionRangeText: () => (
      formatConditionalFormatRanges(getCurrentSelectionRanges(), rangeSeparator)
    ),
    getRulesMenuAvailability: () => {
      const { currentRules, selectionRanges } = getRulesMenuSnapshot();
      return {
        clearSelected: conditionalFormatRulesIntersectRanges(currentRules, selectionRanges),
        clearAll: currentRules.length > 0,
      };
    },
    subscribeSelectionRanges: (listener) => (
      useSpreadsheetStore.subscribe((state, previousState) => {
        const nextRanges = state.selection.ranges;
        if (nextRanges === previousState.selection.ranges) return;
        listener(nextRanges, state.activeSheetId);
      })
    ),
  };
}
