import { reserveConditionalStatistics } from "./statistics-reservation";
import { getConditionalFormatEvaluationCache, recordStatisticsCharges, replayStatisticsCharges } from "./evaluation-cache";
import { readConditionalFormatCell } from "./cell-reader";
import { cellKey } from "@msheet/core/cell-address";
import { normalizeBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  CellFormat,
  ConditionalFormatColorScaleStop,
  ConditionalFormatIconSetThreshold,
  ConditionalFormatRule,
  Worksheet,
} from "@msheet/core/types";
import {
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
} from "./constants";
import {
  evaluateNumberOperand,
  getFormulaRuleAnchor,
} from "./formula-evaluation";
import { isCoordInConditionalFormatRule } from "./rule-normalization";
import type {
  ConditionalFormatColorScaleStats,
  ConditionalFormatDataBarStats,
  ConditionalFormatEvaluationOptions,
  ConditionalFormatIconSetStats,
} from "./types";
import { cellValueToComparableNumber } from "./value-helpers";

function clampRatio(value: number): number {
  return Math.max(0, Math.min(1, value));
}

function ratioBetween(value: number, start: number, end: number): number {
  if (end === start) return 1;
  return clampRatio((value - start) / (end - start));
}

function valueAtPercent(dataMin: number, dataMax: number, percent: number): number {
  return dataMin + ((dataMax - dataMin) * (percent / 100));
}

function valueAtPercentile(sortedValues: number[], percentile: number): number | null {
  if (sortedValues.length === 0) return null;
  if (sortedValues.length === 1) return sortedValues[0] ?? null;

  const rank = ((sortedValues.length - 1) * percentile) / 100;
  const lowerIndex = Math.floor(rank);
  const upperIndex = Math.ceil(rank);
  const lower = sortedValues[lowerIndex];
  const upper = sortedValues[upperIndex];
  if (lower === undefined || upper === undefined) return null;
  return lower + ((upper - lower) * (rank - lowerIndex));
}

function getDataBarAxisRatio(min: number, max: number): number {
  if (min >= 0) return 0;
  if (max <= 0) return 1;
  return ratioBetween(0, min, max);
}

function getDataBarRatio(value: number, min: number, max: number): number {
  if (value < 0) {
    if (min >= 0) return 0;
    return ratioBetween(value, Math.min(0, max), min);
  }

  if (max <= 0) return 0;
  return ratioBetween(value, Math.max(0, min), max);
}

function hexColorChannel(color: string, offset: number): number {
  return Number.parseInt(color.slice(offset, offset + 2), 16);
}

function toHexColorChannel(value: number): string {
  return Math.round(value).toString(16).padStart(2, "0");
}

function interpolateHexColor(minColor: string, maxColor: string, ratio: number): string {
  const minR = hexColorChannel(minColor, 1);
  const minG = hexColorChannel(minColor, 3);
  const minB = hexColorChannel(minColor, 5);
  const maxR = hexColorChannel(maxColor, 1);
  const maxG = hexColorChannel(maxColor, 3);
  const maxB = hexColorChannel(maxColor, 5);

  return `#${
    toHexColorChannel(minR + ((maxR - minR) * ratio))
  }${
    toHexColorChannel(minG + ((maxG - minG) * ratio))
  }${
    toHexColorChannel(minB + ((maxB - minB) * ratio))
  }`;
}

function evaluateColorScaleStopValue(
  stop: ConditionalFormatColorScaleStop | undefined,
  fallbackType: Extract<ConditionalFormatColorScaleStop["type"], "min" | "max">,
  dataMin: number,
  dataMax: number,
  sortedValues: number[],
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): number | null {
  const normalizedStop = stop ?? { type: fallbackType };
  switch (normalizedStop.type) {
    case "min":
      return dataMin;
    case "max":
      return dataMax;
    case "number":
      return Number.isFinite(normalizedStop.value) ? normalizedStop.value : null;
    case "percent":
      return valueAtPercent(dataMin, dataMax, normalizedStop.value);
    case "percentile":
      return valueAtPercentile(sortedValues, normalizedStop.value);
    case "formula":
      return evaluateNumberOperand(
        normalizedStop.value,
        rule,
        sheet,
        getFormulaRuleAnchor(rule),
        options,
        "ruleThreshold",
      );
    case "mid":
      return null;
  }
}

function evaluateColorScaleMidpointValue(
  stop: ConditionalFormatColorScaleStop | undefined,
  scaleMin: number,
  scaleMax: number,
  dataMin: number,
  dataMax: number,
  sortedValues: number[],
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): number | null {
  const normalizedStop = stop ?? { type: "mid" };
  switch (normalizedStop.type) {
    case "mid":
      return scaleMin + ((scaleMax - scaleMin) / 2);
    case "number":
      return Number.isFinite(normalizedStop.value) ? normalizedStop.value : null;
    case "percent":
      return valueAtPercent(dataMin, dataMax, normalizedStop.value);
    case "percentile":
      return valueAtPercentile(sortedValues, normalizedStop.value);
    case "formula":
      return evaluateNumberOperand(
        normalizedStop.value,
        rule,
        sheet,
        getFormulaRuleAnchor(rule),
        options,
        "ruleThreshold",
      );
    case "min":
    case "max":
      return null;
  }
}

function getColorScaleStats(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): ConditionalFormatColorScaleStats | null {
  if (rule.condition.type !== "colorScale") return null;
  if (getConditionalFormatEvaluationCache(options)?.colorScaleStats.has(rule)) {
    replayStatisticsCharges(rule, options);
    return getConditionalFormatEvaluationCache(options)?.colorScaleStats.get(rule) ?? null;
  }

  const recorded = recordStatisticsCharges(options);
  reserveConditionalStatistics(rule, options);
  const visited = new Set<string>();
  const values: number[] = [];

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, row, col, options));
        if (numeric === null) continue;

        values.push(numeric);
      }
    }
  }

  let stats: ConditionalFormatColorScaleStats | null = null;
  values.sort((left, right) => left - right);
  const min = values[0];
  const max = values[values.length - 1];
  if (min !== undefined && max !== undefined) {
    const scaleMin = evaluateColorScaleStopValue(
      rule.condition.min,
      "min",
      min,
      max,
      values,
      rule,
      sheet,
      options,
    );
    const scaleMax = evaluateColorScaleStopValue(
      rule.condition.max,
      "max",
      min,
      max,
      values,
      rule,
      sheet,
      options,
    );

    if (scaleMin !== null && scaleMax !== null) {
      const scaleMid = rule.condition.midColor
        ? evaluateColorScaleMidpointValue(
            rule.condition.mid,
            scaleMin,
            scaleMax,
            min,
            max,
            values,
            rule,
            sheet,
            options,
          )
        : scaleMin + ((scaleMax - scaleMin) / 2);
      if (scaleMid !== null) {
        stats = {
          min: scaleMin,
          mid: scaleMid,
          max: scaleMax,
        };
      }
    }
  }

  getConditionalFormatEvaluationCache(options)?.colorScaleStats.set(rule, stats);
  recorded(rule);
  return stats;
}

export function getColorScalePatch(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): CellFormat | undefined {
  if (rule.condition.type !== "colorScale") return undefined;
  if (!isCoordInConditionalFormatRule(rule, coord)) return undefined;

  const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, coord.row, coord.col, options));
  if (numeric === null) return undefined;

  const stats = getColorScaleStats(rule, sheet, options);
  if (!stats) return undefined;

  const ratio = ratioBetween(numeric, stats.min, stats.max);
  if (rule.condition.midColor && stats.max !== stats.min) {
    const midpoint = stats.mid;
    if (numeric <= midpoint) {
      return {
        bgColor: interpolateHexColor(
          rule.condition.minColor,
          rule.condition.midColor,
          ratioBetween(numeric, stats.min, midpoint),
        ),
      };
    }

    return {
      bgColor: interpolateHexColor(
        rule.condition.midColor,
        rule.condition.maxColor,
        ratioBetween(numeric, midpoint, stats.max),
      ),
    };
  }

  return {
    bgColor: interpolateHexColor(rule.condition.minColor, rule.condition.maxColor, ratio),
  };
}

function getDataBarStats(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): ConditionalFormatDataBarStats | null {
  if (rule.condition.type !== "dataBar") return null;
  if (getConditionalFormatEvaluationCache(options)?.dataBarStats.has(rule)) {
    replayStatisticsCharges(rule, options);
    return getConditionalFormatEvaluationCache(options)?.dataBarStats.get(rule) ?? null;
  }

  const recorded = recordStatisticsCharges(options);
  reserveConditionalStatistics(rule, options);
  const visited = new Set<string>();
  const values: number[] = [];

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, row, col, options));
        if (numeric === null) continue;

        values.push(numeric);
      }
    }
  }

  let stats: ConditionalFormatDataBarStats | null = null;
  values.sort((left, right) => left - right);
  const min = values[0];
  const max = values[values.length - 1];
  if (min !== undefined && max !== undefined) {
    const autoMin = Math.min(0, min);
    const autoMax = Math.max(0, max);
    const resolvedMin = evaluateColorScaleStopValue(
      rule.condition.min,
      "min",
      autoMin,
      autoMax,
      values,
      rule,
      sheet,
      options,
    );
    const resolvedMax = evaluateColorScaleStopValue(
      rule.condition.max,
      "max",
      autoMin,
      autoMax,
      values,
      rule,
      sheet,
      options,
    );

    if (resolvedMin !== null && resolvedMax !== null) {
      const scaleMin = Math.min(resolvedMin, resolvedMax);
      const scaleMax = Math.max(resolvedMin, resolvedMax);
      stats = {
        min: scaleMin,
        max: scaleMax,
        axisRatio: getDataBarAxisRatio(scaleMin, scaleMax),
      };
    }
  }

  getConditionalFormatEvaluationCache(options)?.dataBarStats.set(rule, stats);
  recorded(rule);
  return stats;
}

export function getDataBarPatch(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): CellFormat | undefined {
  if (rule.condition.type !== "dataBar") return undefined;
  if (!isCoordInConditionalFormatRule(rule, coord)) return undefined;

  const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, coord.row, coord.col, options));
  if (numeric === null) return undefined;

  const stats = getDataBarStats(rule, sheet, options);
  if (!stats) return undefined;

  const direction = numeric < 0 ? "negative" : "positive";
  return {
    dataBar: {
      color: direction === "negative"
        ? (rule.condition.negativeColor ?? DEFAULT_DATA_BAR_NEGATIVE_COLOR)
        : rule.condition.color,
      ratio: getDataBarRatio(numeric, stats.min, stats.max),
      axisRatio: stats.axisRatio,
      axisColor: rule.condition.axisColor ?? DEFAULT_DATA_BAR_AXIS_COLOR,
      direction,
      showValue: rule.condition.showValue !== false,
    },
  };
}

function evaluateIconSetThresholdValue(
  threshold: ConditionalFormatIconSetThreshold,
  dataMin: number,
  dataMax: number,
  sortedValues: number[],
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): number | null {
  const value = evaluateNumberOperand(
    threshold.value,
    rule,
    sheet,
    getFormulaRuleAnchor(rule),
    options,
    "ruleThreshold",
  );
  if (value === null) return null;

  switch (threshold.type) {
    case "number":
      return value;
    case "percent":
      return value >= 0 && value <= 100
        ? valueAtPercent(dataMin, dataMax, value)
        : null;
    case "percentile":
      return value >= 0 && value <= 100
        ? valueAtPercentile(sortedValues, value)
        : null;
    case "formula":
      return value;
  }
}

function getIconSetStats(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): ConditionalFormatIconSetStats | null {
  if (rule.condition.type !== "iconSet") return null;
  if (getConditionalFormatEvaluationCache(options)?.iconSetStats.has(rule)) {
    replayStatisticsCharges(rule, options);
    return getConditionalFormatEvaluationCache(options)?.iconSetStats.get(rule) ?? null;
  }

  const recorded = recordStatisticsCharges(options);
  reserveConditionalStatistics(rule, options);
  const visited = new Set<string>();
  const values: number[] = [];
  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);
        const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, row, col, options));
        if (numeric !== null) values.push(numeric);
      }
    }
  }

  values.sort((left, right) => left - right);
  const dataMin = values[0];
  const dataMax = values[values.length - 1];
  let stats: ConditionalFormatIconSetStats | null = null;
  if (dataMin !== undefined && dataMax !== undefined) {
    const low = evaluateIconSetThresholdValue(
      rule.condition.thresholds[0], dataMin, dataMax, values, rule, sheet, options,
    );
    const high = evaluateIconSetThresholdValue(
      rule.condition.thresholds[1], dataMin, dataMax, values, rule, sheet, options,
    );
    if (low !== null && high !== null && low <= high) stats = { low, high };
  }

  getConditionalFormatEvaluationCache(options)?.iconSetStats.set(rule, stats);
  recorded(rule);
  return stats;
}

export function getIconSetPatch(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): CellFormat | undefined {
  if (rule.condition.type !== "iconSet") return undefined;
  if (!isCoordInConditionalFormatRule(rule, coord)) return undefined;

  const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, coord.row, coord.col, options));
  if (numeric === null) return undefined;
  const stats = getIconSetStats(rule, sheet, options);
  if (!stats) return undefined;

  const [lowThreshold, highThreshold] = rule.condition.thresholds;
  const meetsHigh = numeric > stats.high
    || (highThreshold.inclusive !== false && numeric === stats.high);
  const meetsLow = numeric > stats.low
    || (lowThreshold.inclusive !== false && numeric === stats.low);
  const semanticIndex: 0 | 1 | 2 = meetsHigh ? 2 : meetsLow ? 1 : 0;
  const iconIndex = rule.condition.reverse
    ? (2 - semanticIndex) as 0 | 1 | 2
    : semanticIndex;
  return {
    iconSet: {
      iconSet: rule.condition.iconSet,
      iconIndex,
      showValue: rule.condition.showValue !== false,
    },
  };
}
