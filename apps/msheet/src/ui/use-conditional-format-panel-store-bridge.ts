import { useCallback, useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  formatConditionalFormatRanges,
  getConditionalFormatFormulaArgumentSeparator,
} from "../store/conditional-format-helpers";
import { EMPTY_RULES } from "./conditional-format-panel-model";
import type { SelectionRange } from "./spreadsheet-ui-session";

type SelectionRangesListener = (
  nextRanges: SelectionRange[],
  activeSheetId: string,
) => void;

export function useConditionalFormatPanelStoreBridge() {
  const locale = useSpreadsheetStore((state) => state.locale);
  const functionLanguage = useSpreadsheetStore((state) => state.functionLanguage);
  const dateOrderPreference = useSpreadsheetStore((state) => state.dateOrderPreference);
  const decimalSeparator = useSpreadsheetStore((state) => state.decimalSeparator);
  const thousandsSeparator = useSpreadsheetStore((state) => state.thousandsSeparator);
  const currencySymbol = useSpreadsheetStore((state) => state.currencySymbol);
  const allRules = useSpreadsheetStore(
    (state) => state.sheets[state.activeSheetId]?.conditionalFormats ?? EMPTY_RULES,
  );
  const addConditionalFormatRule = useSpreadsheetStore(
    (state) => state.addConditionalFormatRule,
  );
  const updateConditionalFormatRule = useSpreadsheetStore(
    (state) => state.updateConditionalFormatRule,
  );
  const duplicateConditionalFormatRule = useSpreadsheetStore(
    (state) => state.duplicateConditionalFormatRule,
  );
  const deleteConditionalFormatRule = useSpreadsheetStore(
    (state) => state.deleteConditionalFormatRule,
  );
  const clearSelectedConditionalFormatRules = useSpreadsheetStore(
    (state) => state.clearSelectedConditionalFormatRules,
  );
  const clearAllConditionalFormatRules = useSpreadsheetStore(
    (state) => state.clearAllConditionalFormatRules,
  );
  const moveConditionalFormatRule = useSpreadsheetStore(
    (state) => state.moveConditionalFormatRule,
  );
  const setConditionalFormatInputRefs = useSpreadsheetStore(
    (state) => state.setConditionalFormatInputRefs,
  );
  const customColorsKey = useSpreadsheetStore((state) => state.customColors.join("\0"));
  const rememberCustomColor = useSpreadsheetStore((state) => state.rememberCustomColor);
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
  const rangeSeparator = getConditionalFormatFormulaArgumentSeparator();
  const getCurrentSelectionRangeText = useCallback(() => (
    formatConditionalFormatRanges(getCurrentSelectionRanges(), rangeSeparator)
  ), [getCurrentSelectionRanges, rangeSeparator]);
  const customColors = useMemo(
    () => (customColorsKey === "" ? [] : customColorsKey.split("\0")),
    [customColorsKey],
  );

  return {
    addConditionalFormatRule,
    allRules,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    customColors,
    deleteConditionalFormatRule,
    duplicateConditionalFormatRule,
    formatSettings: {
      currencySymbol,
      dateOrderPreference,
      decimalSeparator,
      functionLanguage,
      locale,
      thousandsSeparator,
    },
    getActiveSheetId,
    getCurrentSelectionRanges,
    getCurrentSelectionRangeText,
    getRulesMenuSnapshot,
    moveConditionalFormatRule,
    rangeSeparator,
    rememberCustomColor,
    setConditionalFormatInputRefs,
    subscribeSelectionRanges,
    updateConditionalFormatRule,
  };
}
