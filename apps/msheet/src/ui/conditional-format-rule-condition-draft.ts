import type {
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatTextOperand,
} from "./spreadsheet-ui-session";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import {
  isCellValueOperator,
  isDateOperator,
  isRelativeDateOperator,
  isTwoValueOperator,
  mapTextConditionOption,
} from "./conditional-format-rule-options";
import {
  isFormulaOperandInput,
  normalizeConditionalFormulaInputForUi,
  parseDateInputValue,
} from "./conditional-format-operand-input";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft-types";

function buildFormulaOperand(value: string): ConditionalFormatFormulaOperand | null {
  const formula = normalizeConditionalFormulaInputForUi(value);
  return formula ? { kind: "formula", formula } : null;
}

function buildNumberOperand(value: string): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  const numericValue = Number(trimmed);
  return trimmed.length > 0 && Number.isFinite(numericValue) ? numericValue : null;
}

function buildTextOperand(value: string): ConditionalFormatTextOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  return trimmed.length > 0 ? trimmed : null;
}

function buildDateOperand(value: string): ConditionalFormatNumberOperand | null {
  const trimmed = value.trim();
  if (isFormulaOperandInput(trimmed)) {
    return buildFormulaOperand(trimmed);
  }
  return parseDateInputValue(trimmed);
}

function buildColorScaleStop(
  stopType: ColorScaleStopType,
  value: string,
): ConditionalFormatColorScaleStop | null {
  switch (stopType) {
    case "min":
    case "mid":
    case "max":
      return { type: stopType };
    case "number": {
      const numericValue = Number(value.trim());
      return Number.isFinite(numericValue) ? { type: "number", value: numericValue } : null;
    }
    case "percent":
    case "percentile":
    {
      const numericValue = Number(value.trim());
      return Number.isFinite(numericValue) && numericValue >= 0 && numericValue <= 100
        ? { type: stopType, value: numericValue }
        : null;
    }
    case "formula": {
      const formula = buildFormulaOperand(value);
      return formula ? { type: "formula", value: formula } : null;
    }
  }
}

function buildDataBarStop(
  stopType: ColorScaleStopType,
  value: string,
): ConditionalFormatDataBarStop | null {
  if (stopType === "mid") return null;
  const stop = buildColorScaleStop(stopType, value);
  return stop && stop.type !== "mid" ? stop : null;
}

export function buildConditionalFormatRuleCondition(
  values: ConditionalFormatRuleDraftValues,
): ConditionalFormatCondition | null {
  const {
    colorScaleStops,
    dataBarAxisColor,
    dataBarColor,
    dataBarNegativeColor,
    dataBarShowValue,
    dateValue,
    formulaValue,
    maxColor,
    maxStopType,
    maxStopValue,
    midColor,
    midStopType,
    midStopValue,
    minColor,
    minStopType,
    minStopValue,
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
    {
      const min = buildColorScaleStop(minStopType, minStopValue);
      const mid = colorScaleStops === "3" ? buildColorScaleStop(midStopType, midStopValue) : null;
      const max = buildColorScaleStop(maxStopType, maxStopValue);
      if (!min || !max || (colorScaleStops === "3" && !mid)) return null;
      return {
        type: "colorScale",
        minColor,
        ...(min.type === "min" ? {} : { min }),
        ...(colorScaleStops === "3" ? { midColor } : {}),
        ...(colorScaleStops === "3" && mid && mid.type !== "mid" ? { mid } : {}),
        maxColor,
        ...(max.type === "max" ? {} : { max }),
      };
    }
    case "dataBar":
    {
      const min = buildDataBarStop(minStopType, minStopValue);
      const max = buildDataBarStop(maxStopType, maxStopValue);
      if (!min || !max) return null;
      return {
        type: "dataBar",
        color: dataBarColor,
        ...(dataBarNegativeColor === DEFAULT_DATA_BAR_NEGATIVE_COLOR
          ? {}
          : { negativeColor: dataBarNegativeColor }),
        ...(dataBarAxisColor === DEFAULT_DATA_BAR_AXIS_COLOR
          ? {}
          : { axisColor: dataBarAxisColor }),
        ...(min.type === "min" ? {} : { min }),
        ...(max.type === "max" ? {} : { max }),
        ...(dataBarShowValue ? {} : { showValue: false }),
      };
    }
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
