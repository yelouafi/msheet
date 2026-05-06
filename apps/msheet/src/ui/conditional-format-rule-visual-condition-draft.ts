import type {
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
} from "./spreadsheet-ui-session";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  type ColorScaleStopType,
} from "./conditional-format-visual-model";
import { buildFormulaOperand } from "./conditional-format-rule-operands-draft";
import type { ConditionalFormatRuleDraftValues } from "./conditional-format-rule-draft-types";

type ConditionalFormatColorScaleCondition = Extract<
  ConditionalFormatCondition,
  { type: "colorScale" }
>;

type ConditionalFormatDataBarCondition = Extract<
  ConditionalFormatCondition,
  { type: "dataBar" }
>;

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

export function buildColorScaleCondition(
  values: ConditionalFormatRuleDraftValues,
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

export function buildDataBarCondition(
  values: ConditionalFormatRuleDraftValues,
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
