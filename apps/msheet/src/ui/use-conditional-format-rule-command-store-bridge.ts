import { rememberCustomColor } from "../store/custom-color-model";
import { useSpreadsheetStore } from "../store/spreadsheet-store";

export function useConditionalFormatRuleCommandStoreBridge() {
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

  return {
    addConditionalFormatRule,
    clearAllConditionalFormatRules,
    clearSelectedConditionalFormatRules,
    deleteConditionalFormatRule,
    duplicateConditionalFormatRule,
    moveConditionalFormatRule,
    rememberCustomColor,
    updateConditionalFormatRule,
  };
}
