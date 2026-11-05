import { reserveConditionalStatistics } from "./statistics-reservation";
import type { DeepReadonly } from "@msheet/core/readonly";
import { getConditionalFormatEvaluationCache, recordStatisticsCharges, replayStatisticsCharges } from "./evaluation-cache";
import { readConditionalFormatCell, withConditionalFormatReadScope } from "./cell-reader";
import { normalizeBounds } from "@msheet/core/bounds";
import { cellKey } from "@msheet/core/cell-address";
import { isError } from "@msheet/core/errors";
import {
  numberBackend,
  isNumericValue,
  numericToApproxNumber,
} from "@msheet/core/numeric";
import {
  buildDateSerialFromDate,
  getSerialDateParts,
} from "@msheet/core/temporal";
import type {
  CellCoord,
  CellData,
  ConditionalFormatCondition,
  ConditionalFormatRelativeDateOperator,
  ConditionalFormatRule,
  Worksheet,
} from "@msheet/core/types";
import { NUMBER_COMPARISON_EPSILON } from "./constants";
import {
  evaluateFormulaCondition,
  evaluateNumberOperand,
  evaluateTextOperand,
} from "./formula-evaluation";
import { isCoordInConditionalFormatRule } from "./rule-normalization";
import type { ConditionalFormatEvaluationOptions } from "./types";
import {
  cellHasComparableContent,
  cellValueToComparableNumber,
  cellValueToComparableText,
} from "./value-helpers";
import {
  getColorScalePatch,
  getDataBarPatch,
  getIconSetPatch,
} from "./visual-formats";

function conditionalDuplicateValueKey(cell: DeepReadonly<CellData> | undefined): string | null {
  const value = cell?.value ?? null;
  if (value === null) return null;

  if (typeof value === "string") {
    if (value.length === 0) return null;
    return `text:${value.toLowerCase()}`;
  }

  if (typeof value === "number") {
    if (!Number.isFinite(value)) return null;
    return `number:${Object.is(value, -0) ? 0 : value}`;
  }

  if (typeof value === "boolean") {
    return `boolean:${value}`;
  }

  if (isNumericValue(value)) {
    return `number:${numericToApproxNumber(value)}`;
  }

  if (isError(value)) {
    return `error:${value.toString()}`;
  }

  return null;
}

function getDuplicateValueCounts(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): Map<string, number> {
  const cached = getConditionalFormatEvaluationCache(options)?.duplicateValueCounts.get(rule);
  if (cached) { replayStatisticsCharges(rule, options); return cached; }

  const recorded = recordStatisticsCharges(options);
  reserveConditionalStatistics(rule, options);
  const counts = new Map<string, number>();
  const visited = new Set<string>();

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const valueKey = conditionalDuplicateValueKey(readConditionalFormatCell(sheet, row, col, options));
        if (valueKey === null) continue;
        counts.set(valueKey, (counts.get(valueKey) ?? 0) + 1);
      }
    }
  }

  getConditionalFormatEvaluationCache(options)?.duplicateValueCounts.set(rule, counts);
  recorded(rule);
  return counts;
}

function evaluateDuplicateValueCondition(
  condition: Extract<ConditionalFormatCondition, { type: "duplicateValues" }>,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  const valueKey = conditionalDuplicateValueKey(readConditionalFormatCell(sheet, coord.row, coord.col, options));
  if (valueKey === null) return false;

  const count = getDuplicateValueCounts(rule, sheet, options).get(valueKey) ?? 0;
  return condition.operator === "duplicate" ? count > 1 : count === 1;
}

function getRankedValueCutoff(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): number | null {
  if (rule.condition.type !== "rankedValues") return null;
  if (getConditionalFormatEvaluationCache(options)?.rankedValueCutoffs.has(rule)) {
    replayStatisticsCharges(rule, options);
    return getConditionalFormatEvaluationCache(options)?.rankedValueCutoffs.get(rule) ?? null;
  }

  const recorded = recordStatisticsCharges(options);
  reserveConditionalStatistics(rule, options);
  const values: number[] = [];
  const visited = new Set<string>();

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

  if (values.length === 0) {
    getConditionalFormatEvaluationCache(options)?.rankedValueCutoffs.set(rule, null);
    recorded(rule);
    return null;
  }

  const targetCount = rule.condition.mode === "count"
    ? Math.floor(rule.condition.value)
    : Math.ceil(values.length * (rule.condition.value / 100));
  const cutoffIndex = Math.min(values.length, Math.max(1, targetCount)) - 1;
  values.sort(rule.condition.direction === "top"
    ? (left, right) => right - left
    : (left, right) => left - right);

  const cutoff = values[cutoffIndex] ?? null;
  getConditionalFormatEvaluationCache(options)?.rankedValueCutoffs.set(rule, cutoff);
  recorded(rule);
  return cutoff;
}

function evaluateRankedValueCondition(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  if (rule.condition.type !== "rankedValues") return false;

  const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, coord.row, coord.col, options));
  if (numeric === null) return false;

  const cutoff = getRankedValueCutoff(rule, sheet, options);
  if (cutoff === null) return false;

  return rule.condition.direction === "top"
    ? numeric + NUMBER_COMPARISON_EPSILON >= cutoff
    : numeric - NUMBER_COMPARISON_EPSILON <= cutoff;
}

function getAverageValue(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): number | null {
  if (getConditionalFormatEvaluationCache(options)?.averageValues.has(rule)) {
    replayStatisticsCharges(rule, options);
    return getConditionalFormatEvaluationCache(options)?.averageValues.get(rule) ?? null;
  }

  const recorded = recordStatisticsCharges(options);
  reserveConditionalStatistics(rule, options);
  const visited = new Set<string>();
  let sum = 0;
  let count = 0;

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, row, col, options));
        if (numeric === null) continue;

        sum += numeric;
        count += 1;
      }
    }
  }

  const average = count > 0 ? sum / count : null;
  getConditionalFormatEvaluationCache(options)?.averageValues.set(rule, average);
  recorded(rule);
  return average;
}

function evaluateAverageValueCondition(
  condition: Extract<ConditionalFormatCondition, { type: "averageValues" }>,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  const numeric = cellValueToComparableNumber(readConditionalFormatCell(sheet, coord.row, coord.col, options));
  if (numeric === null) return false;

  const average = getAverageValue(rule, sheet, options);
  if (average === null) return false;

  switch (condition.operator) {
    case "aboveAverage":
      return numeric - average > NUMBER_COMPARISON_EPSILON;
    case "belowAverage":
      return average - numeric > NUMBER_COMPARISON_EPSILON;
    case "atOrAboveAverage":
      return numeric + NUMBER_COMPARISON_EPSILON >= average;
    case "atOrBelowAverage":
      return numeric - NUMBER_COMPARISON_EPSILON <= average;
  }
}

function cellValueToComparableDateSerial(cell: DeepReadonly<CellData> | undefined): number | null {
  const numeric = cellValueToComparableNumber(cell);
  return numeric === null ? null : Math.floor(numeric);
}

function getLocaleFirstDayOfWeek(locale: string | undefined): number {
  try {
    const LocaleCtor = (Intl as typeof Intl & {
      Locale?: new(locale: string) => Intl.Locale;
    }).Locale;
    if (!LocaleCtor || !locale) return 0;
    const firstDay = (new LocaleCtor(locale) as Intl.Locale & {
      weekInfo?: { firstDay?: number };
    }).weekInfo?.firstDay;
    if (typeof firstDay !== "number") return 0;
    return firstDay === 7 ? 0 : Math.max(0, Math.min(6, firstDay));
  } catch {
    return 0;
  }
}

function buildLocalStartOfDay(date: Date): Date {
  return new Date(date.getFullYear(), date.getMonth(), date.getDate());
}

function addLocalDays(date: Date, days: number): Date {
  const next = new Date(date);
  next.setDate(next.getDate() + days);
  return next;
}

function getRelativeDateRange(
  operator: ConditionalFormatRelativeDateOperator,
  now: Date,
  locale: string | undefined,
): { start: number; end: number } {
  const today = buildLocalStartOfDay(now);
  switch (operator) {
    case "yesterday": {
      const target = addLocalDays(today, -1);
      const serial = buildDateSerialFromDate(target);
      return { start: serial, end: serial };
    }
    case "tomorrow": {
      const target = addLocalDays(today, 1);
      const serial = buildDateSerialFromDate(target);
      return { start: serial, end: serial };
    }
    case "today": {
      const serial = buildDateSerialFromDate(today);
      return { start: serial, end: serial };
    }
    case "last7Days": {
      const end = buildDateSerialFromDate(today);
      return { start: end - 6, end };
    }
    case "lastWeek":
    case "thisWeek":
    case "nextWeek": {
      const firstDay = getLocaleFirstDayOfWeek(locale);
      const weekday = today.getDay();
      const currentWeekStart = addLocalDays(today, -((weekday - firstDay + 7) % 7));
      const weekOffset = operator === "lastWeek" ? -7 : operator === "nextWeek" ? 7 : 0;
      const start = addLocalDays(currentWeekStart, weekOffset);
      const end = addLocalDays(start, 6);
      return {
        start: buildDateSerialFromDate(start),
        end: buildDateSerialFromDate(end),
      };
    }
    case "lastMonth":
    case "thisMonth":
    case "nextMonth": {
      const { year, month } = getSerialDateParts(buildDateSerialFromDate(today));
      const monthOffset = operator === "lastMonth" ? -1 : operator === "nextMonth" ? 1 : 0;
      const start = new Date(year, month - 1 + monthOffset, 1);
      const end = new Date(year, month - 1 + monthOffset + 1, 0);
      return {
        start: buildDateSerialFromDate(start),
        end: buildDateSerialFromDate(end),
      };
    }
  }
}

function evaluateDateCondition(
  condition: Extract<ConditionalFormatCondition, { type: "date" }>,
  cell: DeepReadonly<CellData> | undefined,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  const cellDate = cellValueToComparableDateSerial(cell);
  if (cellDate === null) return false;

  switch (condition.operator) {
    case "dateIs":
    case "dateBefore":
    case "dateOnOrBefore":
    case "dateAfter":
    case "dateOnOrAfter":
    {
      const operand = evaluateNumberOperand(condition.value, rule, sheet, coord, options);
      if (operand === null) return false;
      const targetDate = Math.floor(operand);
      switch (condition.operator) {
        case "dateIs":
          return cellDate === targetDate;
        case "dateBefore":
          return cellDate < targetDate;
        case "dateOnOrBefore":
          return cellDate <= targetDate;
        case "dateAfter":
          return cellDate > targetDate;
        case "dateOnOrAfter":
          return cellDate >= targetDate;
      }
    }
    case "today":
    case "yesterday":
    case "tomorrow":
    case "last7Days":
    case "lastWeek":
    case "thisWeek":
    case "nextWeek":
    case "lastMonth":
    case "thisMonth":
    case "nextMonth":
    {
      const { start, end } = getRelativeDateRange(
        condition.operator,
        options.now ?? new Date(),
        options.locale,
      );
      return cellDate >= start && cellDate <= end;
    }
  }

  return false;
}

export function evaluateConditionalFormatRule(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): boolean {
  return withConditionalFormatReadScope(options, scoped => evaluateRule(rule, sheet, coord, scoped));
}

function evaluateRule(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): boolean {
  if (!isCoordInConditionalFormatRule(rule, coord)) return false;

  const cell = readConditionalFormatCell(sheet, coord.row, coord.col, options);
  switch (rule.condition.type) {
    case "cellValue": {
      const numeric = cellValueToComparableNumber(cell);
      if (numeric === null) return false;
      const value = evaluateNumberOperand(rule.condition.value, rule, sheet, coord, options);
      if (value === null) return false;
      switch (rule.condition.operator) {
        case "greaterThan":
          return numeric > value;
        case "greaterThanOrEqual":
          return numeric >= value;
        case "lessThan":
          return numeric < value;
        case "lessThanOrEqual":
          return numeric <= value;
        case "equalTo":
          return Math.abs(numeric - value) <= NUMBER_COMPARISON_EPSILON;
        case "notEqualTo":
          return Math.abs(numeric - value) > NUMBER_COMPARISON_EPSILON;
        case "between": {
          const value2 = evaluateNumberOperand(rule.condition.value2, rule, sheet, coord, options);
          if (value2 === null) return false;
          const low = Math.min(value, value2);
          const high = Math.max(value, value2);
          return numeric >= low && numeric <= high;
        }
        case "notBetween": {
          const value2 = evaluateNumberOperand(rule.condition.value2, rule, sheet, coord, options);
          if (value2 === null) return false;
          const low = Math.min(value, value2);
          const high = Math.max(value, value2);
          return numeric < low || numeric > high;
        }
      }
    }
    case "text": {
      const text = cellValueToComparableText(cell, options.numeric ?? numberBackend).toLowerCase();
      const operand = evaluateTextOperand(rule.condition.value, rule, sheet, coord, options);
      if (operand === null) return false;
      const value = operand.toLowerCase();
      switch (rule.condition.operator) {
        case "contains":
          return text.includes(value);
        case "notContains":
          return !text.includes(value);
        case "beginsWith":
          return text.startsWith(value);
        case "endsWith":
          return text.endsWith(value);
        case "equalTo":
          return text === value;
      }
    }
    case "blank":
      switch (rule.condition.operator) {
        case "blank":
          return !cellHasComparableContent(cell, options.numeric ?? numberBackend);
        case "nonBlank":
          return cellHasComparableContent(cell, options.numeric ?? numberBackend);
      }
    case "error":
      switch (rule.condition.operator) {
        case "error":
          return isError(cell?.value);
        case "nonError":
          return !isError(cell?.value);
      }
    case "duplicateValues":
      return evaluateDuplicateValueCondition(rule.condition, rule, sheet, coord, options);
    case "colorScale":
      return getColorScalePatch(rule, sheet, coord, options) !== undefined;
    case "dataBar":
      return getDataBarPatch(rule, sheet, coord, options) !== undefined;
    case "iconSet":
      return getIconSetPatch(rule, sheet, coord, options) !== undefined;
    case "rankedValues":
      return evaluateRankedValueCondition(rule, sheet, coord, options);
    case "averageValues":
      return evaluateAverageValueCondition(rule.condition, rule, sheet, coord, options);
    case "formula":
      return evaluateFormulaCondition(rule, sheet, coord, options);
    case "date":
      return evaluateDateCondition(rule.condition, cell, rule, sheet, coord, options);
  }
}
