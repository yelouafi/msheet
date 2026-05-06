import {
  formatTemporalInput,
  type ConditionalFormatNumberOperand,
  type ConditionalFormatRule,
  type ConditionalFormatTextOperand,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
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
  RANKED_OPERATOR_OPTIONS,
  TEXT_OPERATOR_OPTIONS,
  getRulePickerGroupIdForOperator,
  type ConditionalFormatConditionOption,
  type RulePickerGroupId,
} from "./conditional-format-rule-options";
import {
  isFormulaOperand,
  localizeConditionalFormulaForUi,
} from "./conditional-format-operand-input";
import type { ConditionalFormatRuleFormRuleOptions } from "./conditional-format-rule-form-contract";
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

  const getOperatorLabel = (value: ConditionalFormatConditionOption) => {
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
  };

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
      options: [...COLOR_SCALE_OPERATOR_OPTIONS, ...DATA_BAR_OPERATOR_OPTIONS],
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
    label: getOperatorLabel(option),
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

  const formatNumberOperandForSummary = (operand: ConditionalFormatNumberOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula)
      : String(operand));

  const formatTextOperandForSummary = (operand: ConditionalFormatTextOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula)
      : operand);

  const formatDateOperandForSummary = (operand: ConditionalFormatNumberOperand) =>
    (isFormulaOperand(operand)
      ? localizeConditionalFormulaForUi(operand.formula)
      : formatTemporalInput(operand, "date", locale, dateOrderPreference));

  const getRuleSummary = (rule: ConditionalFormatRule) => {
    switch (rule.condition.type) {
      case "cellValue":
        switch (rule.condition.operator) {
          case "greaterThan":
            return t("conditionalFormat.ruleSummary.greaterThan", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "greaterThanOrEqual":
            return t("conditionalFormat.ruleSummary.greaterThanOrEqual", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "lessThan":
            return t("conditionalFormat.ruleSummary.lessThan", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "lessThanOrEqual":
            return t("conditionalFormat.ruleSummary.lessThanOrEqual", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "equalTo":
            return t("conditionalFormat.ruleSummary.equalTo", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "notEqualTo":
            return t("conditionalFormat.ruleSummary.notEqualTo", {
              value: formatNumberOperandForSummary(rule.condition.value),
            });
          case "between":
            return t("conditionalFormat.ruleSummary.between", {
              value: formatNumberOperandForSummary(rule.condition.value),
              value2: formatNumberOperandForSummary(rule.condition.value2),
            });
          case "notBetween":
            return t("conditionalFormat.ruleSummary.notBetween", {
              value: formatNumberOperandForSummary(rule.condition.value),
              value2: formatNumberOperandForSummary(rule.condition.value2),
            });
        }
      case "text":
        switch (rule.condition.operator) {
          case "contains":
            return t("conditionalFormat.ruleSummary.textContains", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "notContains":
            return t("conditionalFormat.ruleSummary.textDoesNotContain", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "beginsWith":
            return t("conditionalFormat.ruleSummary.textBeginsWith", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "endsWith":
            return t("conditionalFormat.ruleSummary.textEndsWith", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
          case "equalTo":
            return t("conditionalFormat.ruleSummary.textEqualTo", {
              value: formatTextOperandForSummary(rule.condition.value),
            });
        }
      case "blank":
        switch (rule.condition.operator) {
          case "blank":
            return t("conditionalFormat.ruleSummary.blank");
          case "nonBlank":
            return t("conditionalFormat.ruleSummary.nonBlank");
        }
      case "error":
        switch (rule.condition.operator) {
          case "error":
            return t("conditionalFormat.ruleSummary.error");
          case "nonError":
            return t("conditionalFormat.ruleSummary.nonError");
        }
      case "duplicateValues":
        switch (rule.condition.operator) {
          case "duplicate":
            return t("conditionalFormat.ruleSummary.duplicateValues");
          case "unique":
            return t("conditionalFormat.ruleSummary.uniqueValues");
        }
      case "colorScale":
        return t("conditionalFormat.ruleSummary.colorScale");
      case "dataBar":
        return t("conditionalFormat.ruleSummary.dataBar");
      case "rankedValues":
        if (rule.condition.direction === "top") {
          return rule.condition.mode === "count"
            ? t("conditionalFormat.ruleSummary.topRankedCount", { value: rule.condition.value })
            : t("conditionalFormat.ruleSummary.topRankedPercent", { value: rule.condition.value });
        }
        return rule.condition.mode === "count"
          ? t("conditionalFormat.ruleSummary.bottomRankedCount", { value: rule.condition.value })
          : t("conditionalFormat.ruleSummary.bottomRankedPercent", { value: rule.condition.value });
      case "averageValues":
        switch (rule.condition.operator) {
          case "aboveAverage":
            return t("conditionalFormat.ruleSummary.aboveAverage");
          case "belowAverage":
            return t("conditionalFormat.ruleSummary.belowAverage");
          case "atOrAboveAverage":
            return t("conditionalFormat.ruleSummary.atOrAboveAverage");
          case "atOrBelowAverage":
            return t("conditionalFormat.ruleSummary.atOrBelowAverage");
        }
      case "formula":
        return t("conditionalFormat.ruleSummary.customFormula", {
          formula: localizeConditionalFormulaForUi(rule.condition.formula),
        });
      case "date":
      {
        const value = "value" in rule.condition
          ? formatDateOperandForSummary(rule.condition.value)
          : "";
        switch (rule.condition.operator) {
          case "dateIs":
            return t("conditionalFormat.ruleSummary.dateIs", { value });
          case "dateBefore":
            return t("conditionalFormat.ruleSummary.dateBefore", { value });
          case "dateOnOrBefore":
            return t("conditionalFormat.ruleSummary.dateOnOrBefore", { value });
          case "dateAfter":
            return t("conditionalFormat.ruleSummary.dateAfter", { value });
          case "dateOnOrAfter":
            return t("conditionalFormat.ruleSummary.dateOnOrAfter", { value });
          case "today":
            return t("conditionalFormat.ruleSummary.today");
          case "yesterday":
            return t("conditionalFormat.ruleSummary.yesterday");
          case "tomorrow":
            return t("conditionalFormat.ruleSummary.tomorrow");
          case "last7Days":
            return t("conditionalFormat.ruleSummary.last7Days");
          case "lastWeek":
            return t("conditionalFormat.ruleSummary.lastWeek");
          case "thisWeek":
            return t("conditionalFormat.ruleSummary.thisWeek");
          case "nextWeek":
            return t("conditionalFormat.ruleSummary.nextWeek");
          case "lastMonth":
            return t("conditionalFormat.ruleSummary.lastMonth");
          case "thisMonth":
            return t("conditionalFormat.ruleSummary.thisMonth");
          case "nextMonth":
            return t("conditionalFormat.ruleSummary.nextMonth");
        }
      }
    }
  };

  return {
    formRuleOptions,
    getRuleSummary,
    resolveRuleFamilyOperator,
  };
}
