import {
  addConditionalFormatRule,
  clearAllConditionalFormatRules,
  clearSelectedConditionalFormatRules,
  deleteConditionalFormatRule,
  duplicateConditionalFormatRule,
  moveConditionalFormatRule,
  updateConditionalFormatRule,
} from "../store/conditional-format-rule-command-model";
import { rememberCustomColor } from "../store/custom-color-model";

export function useConditionalFormatRuleCommandStoreBridge() {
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
