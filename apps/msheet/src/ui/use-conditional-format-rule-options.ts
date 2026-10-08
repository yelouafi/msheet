import type { SpreadsheetSettings } from "./spreadsheet-ui-session";
import type { ConditionalFormatSessionBridge } from "./conditional-format-session-bridge";
import type { ConditionalFormatConditionOption } from "./conditional-format-rule-options";
import { buildConditionalFormatRulePickerOptions } from "./conditional-format-rule-picker-options";
import { createConditionalFormatRuleSummaryFormatter } from "./conditional-format-rule-summary";
import {getUiStrings} from "./ui-messages";
import type {DisplayLanguageSetting} from "./display-language";

interface UseConditionalFormatRuleOptionsArgs {
  displayLanguage?: DisplayLanguageSetting;
  conditionalFormatSession: ConditionalFormatSessionBridge;
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  locale: string | undefined;
  operator: ConditionalFormatConditionOption;
}

export function useConditionalFormatRuleOptions({
  displayLanguage,
  conditionalFormatSession,
  dateOrderPreference,
  locale,
  operator,
}: UseConditionalFormatRuleOptionsArgs) {
  const { t } = getUiStrings(displayLanguage);
  const {
    formRuleOptions,
    resolveRuleFamilyOperator,
  } = buildConditionalFormatRulePickerOptions({
    operator,
    t,
  });
  const getRuleSummary = createConditionalFormatRuleSummaryFormatter({
    dateOrderPreference,
    locale,
    localizeFormulaForUi: conditionalFormatSession.localizeFormulaForUi,
    t,
  });

  return {
    formRuleOptions,
    getRuleSummary,
    resolveRuleFamilyOperator,
  };
}
