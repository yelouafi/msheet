import { useCallback } from "react";
import {
  conditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges,
} from "../store/conditional-format-helpers";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { ConditionalFormatRule, SelectionRange } from "./spreadsheet-ui-session";

type SelectionRangesListener = (
  nextRanges: SelectionRange[],
  activeSheetId: string,
) => void;

interface RulesMenuSnapshot {
  currentRules: ConditionalFormatRule[];
  selectionRanges: SelectionRange[];
}

export interface ConditionalFormatSelectionStoreBridge {
  getActiveSheetId: () => string;
  getCurrentSelectionRanges: () => SelectionRange[];
  getCurrentSelectionRangeText: () => string;
  getRulesMenuAvailability: () => {
    clearAll: boolean;
    clearSelected: boolean;
  };
  subscribeSelectionRanges: (
    listener: SelectionRangesListener,
  ) => () => void;
}

function getRulesMenuSnapshot(): RulesMenuSnapshot {
  const state = useSpreadsheetStore.getState();
  return {
    currentRules: state.sheets[state.activeSheetId]?.conditionalFormats ?? [],
    selectionRanges: state.selection.ranges,
  };
}

export function useConditionalFormatSelectionStoreBridge(
  rangeSeparator: string,
): ConditionalFormatSelectionStoreBridge {
  const getActiveSheetId = useCallback(() => (
    useSpreadsheetStore.getState().activeSheetId
  ), []);

  const getCurrentSelectionRanges = useCallback(() => (
    useSpreadsheetStore.getState().selection.ranges
  ), []);

  const getCurrentSelectionRangeText = useCallback(() => (
    formatConditionalFormatRanges(getCurrentSelectionRanges(), rangeSeparator)
  ), [getCurrentSelectionRanges, rangeSeparator]);

  const getRulesMenuAvailability = useCallback(() => {
    const { currentRules, selectionRanges } = getRulesMenuSnapshot();
    return {
      clearSelected: conditionalFormatRulesIntersectRanges(currentRules, selectionRanges),
      clearAll: currentRules.length > 0,
    };
  }, []);

  const subscribeSelectionRanges = useCallback((listener: SelectionRangesListener) => (
    useSpreadsheetStore.subscribe((state, previousState) => {
      const nextRanges = state.selection.ranges;
      if (nextRanges === previousState.selection.ranges) return;
      listener(nextRanges, state.activeSheetId);
    })
  ), []);

  return {
    getActiveSheetId,
    getCurrentSelectionRanges,
    getCurrentSelectionRangeText,
    getRulesMenuAvailability,
    subscribeSelectionRanges,
  };
}
