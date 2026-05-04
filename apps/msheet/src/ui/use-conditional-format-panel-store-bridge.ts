import { useCallback } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { ConditionalFormatRule, SelectionRange } from "./spreadsheet-ui-session";

type SelectionRangesListener = (
  nextRanges: SelectionRange[],
  activeSheetId: string,
) => void;

export function useConditionalFormatPanelStoreBridge(): {
  getActiveSheetId: () => string;
  getCurrentSelectionRanges: () => SelectionRange[];
  getRulesMenuSnapshot: () => {
    currentRules: ConditionalFormatRule[];
    selectionRanges: SelectionRange[];
  };
  subscribeSelectionRanges: (listener: SelectionRangesListener) => () => void;
} {
  const getActiveSheetId = useCallback(() => (
    useSpreadsheetStore.getState().activeSheetId
  ), []);

  const getCurrentSelectionRanges = useCallback(() => (
    useSpreadsheetStore.getState().selection.ranges
  ), []);

  const getRulesMenuSnapshot = useCallback(() => {
    const state = useSpreadsheetStore.getState();
    return {
      currentRules: state.sheets[state.activeSheetId]?.conditionalFormats ?? [],
      selectionRanges: state.selection.ranges,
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
    getRulesMenuSnapshot,
    subscribeSelectionRanges,
  };
}
