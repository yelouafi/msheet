import type { ConditionalFormatCondition } from "./spreadsheet-ui-session";
import {
  isCellValueOperator,
  isDateOperator,
  isRelativeDateOperator,
  isTwoValueOperator,
  mapTextConditionOption,
} from "./conditional-format-rule-options";
import {
  normalizeConditionalFormulaInputForUi,
} from "./conditional-format-operand-input";
import {
  buildDataBarCondition,
  buildColorScaleCondition,
} from "./conditional-format-rule-visual-condition-draft";
import {
  buildDateOperand,
  buildNumberOperand,
  buildTextOperand,
} from "./conditional-format-rule-operands-draft";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft-types";

export function buildConditionalFormatRuleCondition(
  values: ConditionalFormatRuleDraftValues,
): ConditionalFormatCondition | null {
  const {
    dateValue,
    formulaValue,
    operator,
    rankedMode,
    rankedValue,
    textValue,
    threshold,
    threshold2,
  } = values;

  if (isCellValueOperator(operator)) {
    const value = buildNumberOperand(threshold);
    if (value === null) return null;
    if (isTwoValueOperator(operator)) {
      const value2 = buildNumberOperand(threshold2);
      if (value2 === null) return null;
      return {
        type: "cellValue",
        operator,
        value,
        value2,
      };
    }

    return {
      type: "cellValue",
      operator,
      value,
    };
  }

  const textOperator = mapTextConditionOption(operator);
  if (textOperator) {
    const value = buildTextOperand(textValue);
    if (value === null) return null;
    return {
      type: "text",
      operator: textOperator,
      value,
    };
  }

  switch (operator) {
    case "blank":
      return {
        type: "blank",
        operator: "blank",
      };
    case "nonBlank":
      return {
        type: "blank",
        operator: "nonBlank",
      };
    case "error":
      return {
        type: "error",
        operator: "error",
      };
    case "nonError":
      return {
        type: "error",
        operator: "nonError",
      };
    case "duplicateValues":
      return {
        type: "duplicateValues",
        operator: "duplicate",
      };
    case "uniqueValues":
      return {
        type: "duplicateValues",
        operator: "unique",
      };
    case "colorScale":
      return buildColorScaleCondition(values);
    case "dataBar":
      return buildDataBarCondition(values);
    case "topRankedValues":
    case "bottomRankedValues":
      return {
        type: "rankedValues",
        direction: operator === "topRankedValues" ? "top" : "bottom",
        mode: rankedMode,
        value: rankedMode === "count"
          ? Math.floor(Number(rankedValue.trim()))
          : Number(rankedValue.trim()),
      };
    case "aboveAverage":
    case "belowAverage":
    case "atOrAboveAverage":
    case "atOrBelowAverage":
      return {
        type: "averageValues",
        operator,
      };
    case "customFormula":
    {
      const formula = normalizeConditionalFormulaInputForUi(formulaValue);
      if (!formula) return null;
      return {
        type: "formula",
        formula,
      };
    }
    default:
      break;
  }

  if (isDateOperator(operator)) {
    if (isRelativeDateOperator(operator)) {
      return {
        type: "date",
        operator,
      };
    }
    const value = buildDateOperand(dateValue);
    if (value === null) return null;
    return {
      type: "date",
      operator,
      value,
    };
  }

  return null;
}
