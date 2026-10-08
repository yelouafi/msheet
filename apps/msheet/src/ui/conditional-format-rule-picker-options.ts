import {
  AVERAGE_OPERATOR_OPTIONS,
  BLANK_OPERATOR_OPTIONS,
  CELL_VALUE_OPERATOR_OPTIONS,
  COLOR_SCALE_OPERATOR_OPTIONS,
  DATA_BAR_OPERATOR_OPTIONS,
  DATE_OPERATOR_OPTIONS,
  DUPLICATE_OPERATOR_OPTIONS,
  ERROR_OPERATOR_OPTIONS,
  FORMULA_OPERATOR_OPTIONS,
  ICON_SET_OPERATOR_OPTIONS,
  RANKED_OPERATOR_OPTIONS,
  TEXT_OPERATOR_OPTIONS,
  getRulePickerGroupIdForOperator,
  type ConditionalFormatConditionOption,
  type RulePickerGroupId,
} from "./conditional-format-rule-options";
import type { ConditionalFormatRuleFormRuleOptions } from "./conditional-format-rule-form-contract";
import type { getUiStrings } from "./ui-messages";

type UiTranslator = ReturnType<typeof getUiStrings>["t"];

interface BuildConditionalFormatRulePickerOptionsArgs {
  operator: ConditionalFormatConditionOption;
  t: UiTranslator;
}

interface ConditionalFormatRulePickerOptions {
  formRuleOptions: ConditionalFormatRuleFormRuleOptions;
  resolveRuleFamilyOperator: (
    groupId: RulePickerGroupId,
  ) => ConditionalFormatConditionOption | null;
}

function getOperatorLabel(
  value: ConditionalFormatConditionOption,
  t: UiTranslator,
): string {
  switch (value) {
    case "greaterThan":
      return t("conditionalFormat.greaterThan");
    case "greaterThanOrEqual":
      return t("conditionalFormat.greaterThanOrEqual");
    case "lessThan":
      return t("conditionalFormat.lessThan");
    case "lessThanOrEqual":
      return t("conditionalFormat.lessThanOrEqual");
    case "equalTo":
      return t("conditionalFormat.equalTo");
    case "notEqualTo":
      return t("conditionalFormat.notEqualTo");
    case "between":
      return t("conditionalFormat.between");
    case "notBetween":
      return t("conditionalFormat.notBetween");
    case "textContains":
      return t("conditionalFormat.textContains");
    case "textDoesNotContain":
      return t("conditionalFormat.textDoesNotContain");
    case "textBeginsWith":
      return t("conditionalFormat.textBeginsWith");
    case "textEndsWith":
      return t("conditionalFormat.textEndsWith");
    case "textEqualTo":
      return t("conditionalFormat.textEqualTo");
    case "blank":
      return t("conditionalFormat.blank");
    case "nonBlank":
      return t("conditionalFormat.nonBlank");
    case "error":
      return t("conditionalFormat.error");
    case "nonError":
      return t("conditionalFormat.nonError");
    case "duplicateValues":
      return t("conditionalFormat.duplicateValues");
    case "uniqueValues":
      return t("conditionalFormat.uniqueValues");
    case "colorScale":
      return t("conditionalFormat.colorScale");
    case "dataBar":
      return t("conditionalFormat.dataBar");
    case "iconSet":
      return t("conditionalFormat.iconSet");
    case "topRankedValues":
      return t("conditionalFormat.topRankedValues");
    case "bottomRankedValues":
      return t("conditionalFormat.bottomRankedValues");
    case "aboveAverage":
      return t("conditionalFormat.aboveAverage");
    case "belowAverage":
      return t("conditionalFormat.belowAverage");
    case "atOrAboveAverage":
      return t("conditionalFormat.atOrAboveAverage");
    case "atOrBelowAverage":
      return t("conditionalFormat.atOrBelowAverage");
    case "customFormula":
      return t("conditionalFormat.customFormula");
    case "dateIs":
      return t("conditionalFormat.dateIs");
    case "dateBefore":
      return t("conditionalFormat.dateBefore");
    case "dateOnOrBefore":
      return t("conditionalFormat.dateOnOrBefore");
    case "dateAfter":
      return t("conditionalFormat.dateAfter");
    case "dateOnOrAfter":
      return t("conditionalFormat.dateOnOrAfter");
    case "today":
      return t("conditionalFormat.today");
    case "yesterday":
      return t("conditionalFormat.yesterday");
    case "tomorrow":
      return t("conditionalFormat.tomorrow");
    case "last7Days":
      return t("conditionalFormat.last7Days");
    case "lastWeek":
      return t("conditionalFormat.lastWeek");
    case "thisWeek":
      return t("conditionalFormat.thisWeek");
    case "nextWeek":
      return t("conditionalFormat.nextWeek");
    case "lastMonth":
      return t("conditionalFormat.lastMonth");
    case "thisMonth":
      return t("conditionalFormat.thisMonth");
    case "nextMonth":
      return t("conditionalFormat.nextMonth");
  }
}

export function buildConditionalFormatRulePickerOptions({
  operator,
  t,
}: BuildConditionalFormatRulePickerOptionsArgs): ConditionalFormatRulePickerOptions {
  const rulePickerGroups: Array<{
    id: RulePickerGroupId;
    label: string;
    options: ConditionalFormatConditionOption[];
  }> = [
    {
      id: "special",
      label: t("conditionalFormat.specialRules"),
      options: [...BLANK_OPERATOR_OPTIONS, ...ERROR_OPERATOR_OPTIONS, ...DUPLICATE_OPERATOR_OPTIONS],
    },
    {
      id: "visual",
      label: t("conditionalFormat.visualRules"),
      options: [...COLOR_SCALE_OPERATOR_OPTIONS, ...DATA_BAR_OPERATOR_OPTIONS, ...ICON_SET_OPERATOR_OPTIONS],
    },
    {
      id: "rankedAverage",
      label: t("conditionalFormat.rankedAverageRules"),
      options: [...RANKED_OPERATOR_OPTIONS, ...AVERAGE_OPERATOR_OPTIONS],
    },
    {
      id: "number",
      label: t("conditionalFormat.numberRules"),
      options: CELL_VALUE_OPERATOR_OPTIONS,
    },
    {
      id: "text",
      label: t("conditionalFormat.textRules"),
      options: TEXT_OPERATOR_OPTIONS,
    },
    {
      id: "date",
      label: t("conditionalFormat.dateRules"),
      options: DATE_OPERATOR_OPTIONS,
    },
    {
      id: "formula",
      label: t("conditionalFormat.formulaRules"),
      options: FORMULA_OPERATOR_OPTIONS,
    },
  ];
  const selectedRulePickerGroup = rulePickerGroups.find(
    (group) => group.id === getRulePickerGroupIdForOperator(operator),
  ) ?? rulePickerGroups[0];
  const ruleFamilyOptions = rulePickerGroups.map((group) => ({
    value: group.id,
    label: group.label,
  }));
  const ruleOptionChoices = selectedRulePickerGroup.options.map((option) => ({
    value: option,
    label: getOperatorLabel(option, t),
  }));
  const formRuleOptions: ConditionalFormatRuleFormRuleOptions = {
    activeRuleFamilyId: selectedRulePickerGroup.id,
    ruleFamilyOptions,
    ruleOptionChoices,
  };

  const resolveRuleFamilyOperator = (groupId: RulePickerGroupId) => {
    const nextGroup = rulePickerGroups.find((group) => group.id === groupId);
    if (!nextGroup) return null;
    return nextGroup.options.includes(operator) ? operator : nextGroup.options[0];
  };

  return {
    formRuleOptions,
    resolveRuleFamilyOperator,
  };
}
