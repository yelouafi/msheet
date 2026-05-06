import type { SpreadsheetSettings } from "./spreadsheet-ui-session";
import type { ConditionalFormatConditionOption } from "./conditional-format-rule-options";
import { buildConditionalFormatRulePickerOptions } from "./conditional-format-rule-picker-options";
import { createConditionalFormatRuleSummaryFormatter } from "./conditional-format-rule-summary";
import { useUiStrings } from "./ui-i18n";

interface UseConditionalFormatRuleOptionsArgs {
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  locale: string | undefined;
  operator: ConditionalFormatConditionOption;
}

export function useConditionalFormatRuleOptions({
  dateOrderPreference,
  locale,
  operator,
}: UseConditionalFormatRuleOptionsArgs) {
  const { t } = useUiStrings();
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
    t,
  });

  return {
    formRuleOptions,
    getRuleSummary,
    resolveRuleFamilyOperator,
  };
}
