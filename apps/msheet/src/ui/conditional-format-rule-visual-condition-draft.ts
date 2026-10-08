import type {
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatIconSetThreshold,
} from "./spreadsheet-ui-session";
import type { ConditionalFormatFormulaInputService } from "./conditional-format-session-bridge";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import {
  buildFormulaOperand,
  buildNumberOperand,
} from "./conditional-format-rule-operands-draft";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft-types";

type ConditionalFormatColorScaleCondition = Extract<
  ConditionalFormatCondition,
  { type: "colorScale" }
>;

type ConditionalFormatDataBarCondition = Extract<
  ConditionalFormatCondition,
  { type: "dataBar" }
>;

type ConditionalFormatIconSetCondition = Extract<
  ConditionalFormatCondition,
  { type: "iconSet" }
>;

function buildColorScaleStop(
  stopType: ColorScaleStopType,
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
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
      const formula = buildFormulaOperand(value, formulaInput);
      return formula ? { type: "formula", value: formula } : null;
    }
  }
}

function buildDataBarStop(
  stopType: ColorScaleStopType,
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatDataBarStop | null {
  if (stopType === "mid") return null;
  const stop = buildColorScaleStop(stopType, value, formulaInput);
  return stop && stop.type !== "mid" ? stop : null;
}

function buildIconSetThreshold(
  stopType: ColorScaleStopType,
  value: string,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatIconSetThreshold | null {
  if (stopType === "min" || stopType === "mid" || stopType === "max") return null;
  if (stopType === "formula") {
    const formula = buildFormulaOperand(value, formulaInput);
    return formula ? { type: "formula", value: formula } : null;
  }

  const operand = buildNumberOperand(value, formulaInput);
  if (operand === null) return null;
  if (
    typeof operand === "number"
    && stopType !== "number"
    && (operand < 0 || operand > 100)
  ) {
    return null;
  }
  return { type: stopType, value: operand };
}

export function buildColorScaleCondition(
  values: ConditionalFormatRuleDraftValues,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatColorScaleCondition | null {
  const {
    colorScaleStops,
    maxColor,
    maxStopType,
    maxStopValue,
    midColor,
    midStopType,
    midStopValue,
    minColor,
    minStopType,
    minStopValue,
  } = values;
  const min = buildColorScaleStop(minStopType, minStopValue, formulaInput);
  const mid = colorScaleStops === "3"
    ? buildColorScaleStop(midStopType, midStopValue, formulaInput)
    : null;
  const max = buildColorScaleStop(maxStopType, maxStopValue, formulaInput);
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

export function buildDataBarCondition(
  values: ConditionalFormatRuleDraftValues,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatDataBarCondition | null {
  const {
    dataBarAxisColor,
    dataBarColor,
    dataBarNegativeColor,
    dataBarShowValue,
    maxStopType,
    maxStopValue,
    minStopType,
    minStopValue,
  } = values;
  const min = buildDataBarStop(minStopType, minStopValue, formulaInput);
  const max = buildDataBarStop(maxStopType, maxStopValue, formulaInput);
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

export function buildIconSetCondition(
  values: ConditionalFormatRuleDraftValues,
  formulaInput: ConditionalFormatFormulaInputService,
): ConditionalFormatIconSetCondition | null {
  const low = buildIconSetThreshold(values.minStopType, values.minStopValue, formulaInput);
  const high = buildIconSetThreshold(values.maxStopType, values.maxStopValue, formulaInput);
  if (!low || !high) return null;
  return {
    type: "iconSet",
    iconSet: values.iconSet,
    thresholds: [low, high],
    ...(values.iconSetReverse ? { reverse: true } : {}),
    ...(values.iconSetShowValue ? {} : { showValue: false }),
  };
}
