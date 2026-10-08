import {
  formatTemporalInput,
  type ConditionalFormatNumberOperand,
  type ConditionalFormatRuleReadView,
  type ConditionalFormatTextOperand,
  type SpreadsheetSettings,
} from "./spreadsheet-ui-session";
import {
  isFormulaOperand,
} from "./conditional-format-operand-input";
import type { getUiStrings } from "./ui-messages";

type UiTranslator = ReturnType<typeof getUiStrings>["t"];

interface CreateConditionalFormatRuleSummaryFormatterArgs {
  dateOrderPreference: SpreadsheetSettings["dateOrderPreference"];
  locale: string | undefined;
  localizeFormulaForUi: (formula: string) => string;
  t: UiTranslator;
}

export function createConditionalFormatRuleSummaryFormatter({
  dateOrderPreference,
  locale,
  localizeFormulaForUi,
  t,
}: CreateConditionalFormatRuleSummaryFormatterArgs) {
  const formatNumberOperandForSummary = (operand: ConditionalFormatNumberOperand) =>
    (isFormulaOperand(operand)
      ? localizeFormulaForUi(operand.formula)
      : String(operand));

  const formatTextOperandForSummary = (operand: ConditionalFormatTextOperand) =>
    (isFormulaOperand(operand)
      ? localizeFormulaForUi(operand.formula)
      : operand);

  const formatDateOperandForSummary = (operand: ConditionalFormatNumberOperand) =>
    (isFormulaOperand(operand)
      ? localizeFormulaForUi(operand.formula)
      : formatTemporalInput(operand, "date", locale, dateOrderPreference));

  return (rule: ConditionalFormatRuleReadView) => {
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
      case "iconSet": {
        const set = rule.condition.iconSet === "3Arrows"
          ? t("conditionalFormat.iconSet3Arrows")
          : rule.condition.iconSet === "3ArrowsGray"
            ? t("conditionalFormat.iconSet3ArrowsGray")
            : rule.condition.iconSet === "3TrafficLights1"
              ? t("conditionalFormat.iconSet3TrafficLights1")
              : t("conditionalFormat.iconSet3TrafficLights2");
        return t("conditionalFormat.ruleSummary.iconSet", { set });
      }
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
          formula: localizeFormulaForUi(rule.condition.formula),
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
}
