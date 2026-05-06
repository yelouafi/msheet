import { useMemo } from "react";
import {
  conditionalFormatRulesIntersectRanges,
  formatConditionalFormatRanges,
  formatConditionalFormulaReferenceRanges,
  getConditionalFormatRangeHighlightRefs,
  getConditionalFormulaHighlightRefs,
  isConditionalFormulaOperandInput,
  isValidConditionalFormulaOperandInput,
  localizeConditionalFormulaForUi,
  normalizeConditionalFormulaInputForUi,
  parseConditionalFormatRangeText,
  startConditionalFormulaReferenceEdit,
} from "../store/conditional-format-helpers";
import type { ConditionalFormatSessionBridge } from "./conditional-format-session-bridge";

export function useConditionalFormatSessionStoreBridge(): ConditionalFormatSessionBridge {
  return useMemo(
    () => ({
      formatFormulaReferenceRanges: formatConditionalFormulaReferenceRanges,
      formatRanges: formatConditionalFormatRanges,
      getFormulaHighlightRefs: getConditionalFormulaHighlightRefs,
      getRangeHighlightRefs: getConditionalFormatRangeHighlightRefs,
      isFormulaOperandInput: isConditionalFormulaOperandInput,
      isValidFormulaOperandInput: isValidConditionalFormulaOperandInput,
      localizeFormulaForUi: localizeConditionalFormulaForUi,
      normalizeFormulaInputForUi: normalizeConditionalFormulaInputForUi,
      parseRangeText: parseConditionalFormatRangeText,
      rulesIntersectRanges: conditionalFormatRulesIntersectRanges,
      startFormulaReferenceEdit: startConditionalFormulaReferenceEdit,
    }),
    [],
  );
}
