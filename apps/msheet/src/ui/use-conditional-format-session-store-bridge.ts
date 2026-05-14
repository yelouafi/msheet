import { useMemo } from "react";
import {
  conditionalFormatRulesIntersectRanges,
  clearConditionalFormatReferenceHighlightSource,
  formatConditionalFormatRanges,
  formatConditionalFormulaReferenceRanges,
  isConditionalFormulaOperandInput,
  isValidConditionalFormulaOperandInput,
  localizeConditionalFormulaForUi,
  normalizeConditionalFormulaInputForUi,
  parseConditionalFormatRangeText,
  setConditionalFormatReferenceHighlightSource,
  startConditionalFormulaReferenceEdit,
} from "../store/conditional-format-helpers";
import type { ConditionalFormatSessionBridge } from "./conditional-format-session-bridge";

export function useConditionalFormatSessionStoreBridge(): ConditionalFormatSessionBridge {
  return useMemo(
    () => ({
      formatFormulaReferenceRanges: formatConditionalFormulaReferenceRanges,
      formatRanges: formatConditionalFormatRanges,
      isFormulaOperandInput: isConditionalFormulaOperandInput,
      isValidFormulaOperandInput: isValidConditionalFormulaOperandInput,
      localizeFormulaForUi: localizeConditionalFormulaForUi,
      normalizeFormulaInputForUi: normalizeConditionalFormulaInputForUi,
      parseRangeText: parseConditionalFormatRangeText,
      rulesIntersectRanges: conditionalFormatRulesIntersectRanges,
      setReferenceHighlightSource: setConditionalFormatReferenceHighlightSource,
      clearReferenceHighlightSource: clearConditionalFormatReferenceHighlightSource,
      startFormulaReferenceEdit: startConditionalFormulaReferenceEdit,
    }),
    [],
  );
}
