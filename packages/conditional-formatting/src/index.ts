import { cellKey } from "@msheet/core/cell-address";
import type {
  CellCoord,
  CellData,
  CellFormat,
  CellRef,
  ConditionalFormatAverageValueOperator,
  ConditionalFormatBlankOperator,
  ConditionalFormatCellValueOperator,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatDateOperator,
  ConditionalFormatDuplicateValueOperator,
  ConditionalFormatErrorOperator,
  ConditionalFormatFormulaOperand,
  ConditionalFormatNumberOperand,
  ConditionalFormatRelativeDateOperator,
  ConditionalFormatRankedValueDirection,
  ConditionalFormatRankedValueMode,
  ConditionalFormatRule,
  ConditionalFormatTextOperator,
  ConditionalFormatTextOperand,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
import { SpreadsheetError, ErrorType, isError } from "@msheet/core/errors";
import {
  isNumericValue,
  numberBackend,
  numericToApproxNumber,
  type NumericBackend,
} from "@msheet/core/numeric";
import {
  buildDateSerialFromDate,
  getSerialDateParts,
  type DateOrderPreference,
} from "@msheet/core/temporal";
import type { ASTNode } from "@msheet/formula/ast";
import {
  coerceScalarToNumeric,
  coerceScalarToText,
  isTruthyValue,
} from "@msheet/formula/coercion";
import { evaluate } from "@msheet/formula/evaluator";
import type { EvalContext } from "@msheet/formula/eval-context";
import type { FormulaFunctionRegistry } from "@msheet/formula/function-registry";
import { parse } from "@msheet/formula/parser";
import {
  getArrayLikeTopLeftValue,
  isArrayLikeValue,
  materializeFormulaResult,
  type FormulaResult,
} from "@msheet/formula/reference-value";
import { tokenize } from "@msheet/formula/tokenizer";
import {
  getFormulaExpression,
  normalizeFormulaInput,
} from "./formula-input";
import {
  cloneCellFormat,
  mergeCellFormats,
  normalizeCellFormat,
} from "@msheet/core/cell-format";
import { normalizeBounds } from "@msheet/core/bounds";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import { normalizeNamedRangeKey } from "@msheet/core/named-ranges";
import { resolveNamedRangeFormulaResult } from "@msheet/formula/grid-runtime";

export interface ConditionalFormatRuleInput {
  id?: string;
  ranges: ConditionalFormatRule["ranges"];
  priority?: number;
  stopIfTrue?: boolean;
  condition: ConditionalFormatCondition;
  format: Partial<CellFormat>;
}

export interface ConditionalFormatEvaluationOptions {
  sheets?: Record<string, Worksheet>;
  sheetOrder?: string[];
  namedRanges?: Record<string, NamedRange>;
  cache?: ConditionalFormatEvaluationCache;
  numeric?: NumericBackend;
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
  functionRegistry?: FormulaFunctionRegistry;
}

export interface ConditionalFormatEvaluationCache {
  duplicateValueCounts: WeakMap<ConditionalFormatRule, Map<string, number>>;
  colorScaleStats: WeakMap<ConditionalFormatRule, ConditionalFormatColorScaleStats | null>;
  dataBarStats: WeakMap<ConditionalFormatRule, ConditionalFormatDataBarStats | null>;
  rankedValueCutoffs: WeakMap<ConditionalFormatRule, number | null>;
  averageValues: WeakMap<ConditionalFormatRule, number | null>;
}

export interface ConditionalFormatNormalizationOptions {
  functionRegistry?: FormulaFunctionRegistry;
}

export interface ConditionalFormatStorageService {
  normalizeFormulaInput(
    formula: string,
    options?: ConditionalFormatNormalizationOptions,
  ): string | null;
  normalizeRule(
    input: ConditionalFormatRuleInput,
    fallbackPriority?: number,
    options?: ConditionalFormatNormalizationOptions,
  ): ConditionalFormatRule | null;
  normalizeRules(
    rules: ConditionalFormatRule[] | undefined,
    options?: ConditionalFormatNormalizationOptions,
  ): ConditionalFormatRule[];
  normalizeSheet(
    sheet: Worksheet,
    options?: ConditionalFormatNormalizationOptions,
  ): void;
}

interface ConditionalFormatColorScaleStats {
  min: number;
  mid: number;
  max: number;
}

interface ConditionalFormatDataBarStats {
  min: number;
  max: number;
  axisRatio: number;
}

const DEFAULT_DATA_BAR_NEGATIVE_COLOR = "#ea4335";
const DEFAULT_DATA_BAR_AXIS_COLOR = "#6b7280";

const CONDITIONAL_FORMAT_KEYS: Array<keyof CellFormat> = [
  "bold",
  "italic",
  "underline",
  "strikethrough",
  "fontFamily",
  "fontSize",
  "textColor",
  "bgColor",
  "align",
  "verticalAlign",
  "wrapStyle",
  "displayFormat",
  "displayFormatSource",
  "dataBar",
];

const CELL_VALUE_OPERATORS = new Set<ConditionalFormatCellValueOperator>([
  "greaterThan",
  "greaterThanOrEqual",
  "lessThan",
  "lessThanOrEqual",
  "equalTo",
  "notEqualTo",
  "between",
  "notBetween",
]);
const TEXT_OPERATORS = new Set<ConditionalFormatTextOperator>([
  "contains",
  "notContains",
  "beginsWith",
  "endsWith",
  "equalTo",
]);
const BLANK_OPERATORS = new Set<ConditionalFormatBlankOperator>([
  "blank",
  "nonBlank",
]);
const ERROR_OPERATORS = new Set<ConditionalFormatErrorOperator>([
  "error",
  "nonError",
]);
const DUPLICATE_VALUE_OPERATORS = new Set<ConditionalFormatDuplicateValueOperator>([
  "duplicate",
  "unique",
]);
const RANKED_VALUE_DIRECTIONS = new Set<ConditionalFormatRankedValueDirection>([
  "top",
  "bottom",
]);
const RANKED_VALUE_MODES = new Set<ConditionalFormatRankedValueMode>([
  "count",
  "percent",
]);
const AVERAGE_VALUE_OPERATORS = new Set<ConditionalFormatAverageValueOperator>([
  "aboveAverage",
  "belowAverage",
  "atOrAboveAverage",
  "atOrBelowAverage",
]);
const DATE_OPERATORS = new Set<ConditionalFormatDateOperator>([
  "dateIs",
  "dateBefore",
  "dateOnOrBefore",
  "dateAfter",
  "dateOnOrAfter",
  "today",
  "yesterday",
  "tomorrow",
  "last7Days",
  "lastWeek",
  "thisWeek",
  "nextWeek",
  "lastMonth",
  "thisMonth",
  "nextMonth",
]);
const NUMBER_COMPARISON_EPSILON = 1e-9;
const EMPTY_CONDITIONAL_FORMAT_RULES: ConditionalFormatRule[] = [];
const normalizedConditionalFormatRulesCache = new WeakMap<
  ConditionalFormatRule[],
  ConditionalFormatRule[]
>();
const conditionalFormulaAstCache = new Map<string, ASTNode | null>();
const conditionalFormulaAstCachesByRegistry = new WeakMap<
  FormulaFunctionRegistry,
  Map<string, ASTNode | null>
>();
const CONDITIONAL_FORMULA_AST_CACHE_LIMIT = 1_000;

export function createConditionalFormatEvaluationCache(): ConditionalFormatEvaluationCache {
  return {
    duplicateValueCounts: new WeakMap(),
    colorScaleStats: new WeakMap(),
    dataBarStats: new WeakMap(),
    rankedValueCutoffs: new WeakMap(),
    averageValues: new WeakMap(),
  };
}

function getConditionalFormulaAstCache(
  functionRegistry?: FormulaFunctionRegistry,
): Map<string, ASTNode | null> {
  if (!functionRegistry) return conditionalFormulaAstCache;

  const existingCache = conditionalFormulaAstCachesByRegistry.get(functionRegistry);
  if (existingCache) return existingCache;

  const createdCache = new Map<string, ASTNode | null>();
  conditionalFormulaAstCachesByRegistry.set(functionRegistry, createdCache);
  return createdCache;
}

export function normalizeConditionalFormatFormulaInput(
  formula: string,
  options: Pick<ConditionalFormatEvaluationOptions, "functionRegistry"> = {},
): string | null {
  const trimmed = formula.trim();
  if (trimmed.length === 0) return null;

  const normalized = normalizeFormulaInput(
    trimmed.startsWith("=") || trimmed.startsWith("+") ? trimmed : `=${trimmed}`,
  );
  const expression = getFormulaExpression(normalized);
  if (!expression?.trim()) return null;

  try {
    parse(tokenize(expression), {
      functionRegistry: options.functionRegistry,
    });
  } catch {
    return null;
  }

  return normalized;
}

function isFormulaOperand(operand: unknown): operand is ConditionalFormatFormulaOperand {
  return (
    typeof operand === "object"
    && operand !== null
    && (operand as { kind?: unknown }).kind === "formula"
    && typeof (operand as { formula?: unknown }).formula === "string"
  );
}

function cloneNumberOperand(
  operand: ConditionalFormatNumberOperand,
): ConditionalFormatNumberOperand {
  return isFormulaOperand(operand)
    ? { kind: "formula", formula: operand.formula }
    : operand;
}

function cloneTextOperand(
  operand: ConditionalFormatTextOperand,
): ConditionalFormatTextOperand {
  return isFormulaOperand(operand)
    ? { kind: "formula", formula: operand.formula }
    : operand;
}

function normalizeFormulaOperand(
  operand: ConditionalFormatFormulaOperand,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatFormulaOperand | null {
  const formula = normalizeConditionalFormatFormulaInput(operand.formula, options);
  return formula ? { kind: "formula", formula } : null;
}

function cloneColorScaleStop(
  stop: ConditionalFormatColorScaleStop | undefined,
): ConditionalFormatColorScaleStop | undefined {
  if (!stop) return undefined;
  switch (stop.type) {
    case "min":
    case "mid":
    case "max":
      return { type: stop.type };
    case "number":
      return { type: "number", value: stop.value };
    case "percent":
      return { type: "percent", value: stop.value };
    case "percentile":
      return { type: "percentile", value: stop.value };
    case "formula":
      return { type: "formula", value: { ...stop.value } };
  }
}

function cloneDataBarStop(
  stop: ConditionalFormatDataBarStop | undefined,
): ConditionalFormatDataBarStop | undefined {
  return cloneColorScaleStop(stop) as ConditionalFormatDataBarStop | undefined;
}

function normalizeNumberOperand(
  operand: ConditionalFormatNumberOperand,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatNumberOperand | null {
  if (typeof operand === "number") {
    return Number.isFinite(operand) ? operand : null;
  }

  if (isFormulaOperand(operand)) {
    return normalizeFormulaOperand(operand, options);
  }

  return null;
}

function normalizeDateOperand(
  operand: ConditionalFormatNumberOperand,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatNumberOperand | null {
  const normalized = normalizeNumberOperand(operand, options);
  if (normalized === null) return null;
  return typeof normalized === "number" ? Math.floor(normalized) : normalized;
}

function normalizeTextOperand(
  operand: ConditionalFormatTextOperand,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatTextOperand | null {
  if (typeof operand === "string") {
    const value = operand.trim();
    return value.length > 0 ? value : null;
  }

  if (isFormulaOperand(operand)) {
    return normalizeFormulaOperand(operand, options);
  }

  return null;
}

function normalizeColorScaleStop(
  stop: ConditionalFormatColorScaleStop | undefined,
  fallbackType: Extract<ConditionalFormatColorScaleStop["type"], "min" | "mid" | "max">,
  allowedAutoTypes: ReadonlySet<Extract<ConditionalFormatColorScaleStop["type"], "min" | "mid" | "max">>,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatColorScaleStop | null {
  if (!stop) return { type: fallbackType };

  switch (stop.type) {
    case "min":
    case "mid":
    case "max":
      return allowedAutoTypes.has(stop.type) ? { type: stop.type } : null;
    case "number":
      return Number.isFinite(stop.value)
        ? { type: "number", value: stop.value }
        : null;
    case "percent":
    case "percentile":
      return Number.isFinite(stop.value) && stop.value >= 0 && stop.value <= 100
        ? { type: stop.type, value: stop.value }
        : null;
    case "formula": {
      const value = normalizeFormulaOperand(stop.value, options);
      return value ? { type: "formula", value } : null;
    }
  }
}

function normalizeDataBarStop(
  stop: ConditionalFormatDataBarStop | undefined,
  fallbackType: Extract<ConditionalFormatDataBarStop["type"], "min" | "max">,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatDataBarStop | null {
  const normalized = normalizeColorScaleStop(
    stop,
    fallbackType,
    new Set([fallbackType]),
    options,
  );
  return normalized && normalized.type !== "mid"
    ? normalized as ConditionalFormatDataBarStop
    : null;
}

function cloneCondition(condition: ConditionalFormatCondition): ConditionalFormatCondition {
  switch (condition.type) {
    case "cellValue": {
      switch (condition.operator) {
        case "between":
        case "notBetween":
          return {
            type: "cellValue",
            operator: condition.operator,
            value: cloneNumberOperand(condition.value),
            value2: cloneNumberOperand(condition.value2),
          };
        default:
          return {
            type: "cellValue",
            operator: condition.operator,
            value: cloneNumberOperand(condition.value),
          };
      }
    }
    case "text":
      return {
        type: "text",
        operator: condition.operator,
        value: cloneTextOperand(condition.value),
      };
    case "blank":
      return {
        type: "blank",
        operator: condition.operator,
      };
    case "error":
      return {
        type: "error",
        operator: condition.operator,
      };
    case "duplicateValues":
      return {
        type: "duplicateValues",
        operator: condition.operator,
      };
    case "colorScale":
      return {
        type: "colorScale",
        minColor: condition.minColor,
        ...(condition.min ? { min: cloneColorScaleStop(condition.min) } : {}),
        ...(condition.midColor ? { midColor: condition.midColor } : {}),
        ...(condition.mid ? { mid: cloneColorScaleStop(condition.mid) } : {}),
        maxColor: condition.maxColor,
        ...(condition.max ? { max: cloneColorScaleStop(condition.max) } : {}),
      };
    case "dataBar":
      return {
        type: "dataBar",
        color: condition.color,
        ...(condition.negativeColor ? { negativeColor: condition.negativeColor } : {}),
        ...(condition.axisColor ? { axisColor: condition.axisColor } : {}),
        ...(condition.min ? { min: cloneDataBarStop(condition.min) } : {}),
        ...(condition.max ? { max: cloneDataBarStop(condition.max) } : {}),
        ...(condition.showValue === false ? { showValue: false } : {}),
      };
    case "rankedValues":
      return {
        type: "rankedValues",
        direction: condition.direction,
        mode: condition.mode,
        value: condition.value,
      };
    case "averageValues":
      return {
        type: "averageValues",
        operator: condition.operator,
      };
    case "formula":
      return {
        type: "formula",
        formula: condition.formula,
      };
    case "date":
      switch (condition.operator) {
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
          return {
            type: "date",
            operator: condition.operator,
          };
        default:
          return {
            type: "date",
            operator: condition.operator,
            value: cloneNumberOperand(condition.value),
          };
      }
  }
}

function normalizeCondition(
  condition: ConditionalFormatCondition,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatCondition | null {
  switch (condition.type) {
    case "cellValue": {
      if (!CELL_VALUE_OPERATORS.has(condition.operator)) return null;
      const value = normalizeNumberOperand(condition.value, options);
      if (value === null) return null;
      switch (condition.operator) {
        case "between":
        case "notBetween": {
          const value2 = normalizeNumberOperand(condition.value2, options);
          if (value2 === null) return null;
          if (typeof value === "number" && typeof value2 === "number") {
            const low = Math.min(value, value2);
            const high = Math.max(value, value2);
            return {
              type: "cellValue",
              operator: condition.operator,
              value: low,
              value2: high,
            };
          }
          return {
            type: "cellValue",
            operator: condition.operator,
            value,
            value2,
          };
        }
        default:
          return {
            type: "cellValue",
            operator: condition.operator,
            value,
          };
      }
    }
    case "text": {
      if (!TEXT_OPERATORS.has(condition.operator)) return null;
      const value = normalizeTextOperand(condition.value, options);
      if (value === null) return null;
      return {
        type: "text",
        operator: condition.operator,
        value,
      };
    }
    case "blank":
      if (!BLANK_OPERATORS.has(condition.operator)) return null;
      return {
        type: "blank",
        operator: condition.operator,
      };
    case "error":
      if (!ERROR_OPERATORS.has(condition.operator)) return null;
      return {
        type: "error",
        operator: condition.operator,
      };
    case "duplicateValues":
      if (!DUPLICATE_VALUE_OPERATORS.has(condition.operator)) return null;
      return {
        type: "duplicateValues",
        operator: condition.operator,
      };
    case "colorScale": {
      const minColor = normalizeDocumentColor(condition.minColor);
      const midColor = normalizeDocumentColor(condition.midColor);
      const maxColor = normalizeDocumentColor(condition.maxColor);
      const min = normalizeColorScaleStop(condition.min, "min", new Set(["min"]), options);
      const mid = condition.midColor !== undefined || condition.mid !== undefined
        ? normalizeColorScaleStop(condition.mid, "mid", new Set(["mid"]), options)
        : undefined;
      const max = normalizeColorScaleStop(condition.max, "max", new Set(["max"]), options);
      if (condition.midColor !== undefined && !midColor) return null;
      if (condition.mid !== undefined && condition.midColor === undefined) return null;
      if (!minColor || !maxColor || !min || !max || mid === null) return null;
      return {
        type: "colorScale",
        minColor,
        ...(min.type === "min" ? {} : { min }),
        ...(midColor ? { midColor } : {}),
        ...(mid && mid.type !== "mid" ? { mid } : {}),
        maxColor,
        ...(max.type === "max" ? {} : { max }),
      };
    }
    case "dataBar": {
      const color = normalizeDocumentColor(condition.color);
      const negativeColor = normalizeDocumentColor(condition.negativeColor);
      const axisColor = normalizeDocumentColor(condition.axisColor);
      const min = normalizeDataBarStop(condition.min, "min", options);
      const max = normalizeDataBarStop(condition.max, "max", options);
      if (condition.negativeColor !== undefined && !negativeColor) return null;
      if (condition.axisColor !== undefined && !axisColor) return null;
      if (!color || !min || !max) return null;
      return {
        type: "dataBar",
        color,
        ...(negativeColor && negativeColor !== DEFAULT_DATA_BAR_NEGATIVE_COLOR ? { negativeColor } : {}),
        ...(axisColor && axisColor !== DEFAULT_DATA_BAR_AXIS_COLOR ? { axisColor } : {}),
        ...(min.type === "min" ? {} : { min }),
        ...(max.type === "max" ? {} : { max }),
        ...(condition.showValue === false ? { showValue: false } : {}),
      };
    }
    case "rankedValues": {
      if (!RANKED_VALUE_DIRECTIONS.has(condition.direction)) return null;
      if (!RANKED_VALUE_MODES.has(condition.mode)) return null;
      if (!Number.isFinite(condition.value)) return null;

      if (condition.mode === "count") {
        const count = Math.floor(condition.value);
        if (count < 1) return null;
        return {
          type: "rankedValues",
          direction: condition.direction,
          mode: "count",
          value: count,
        };
      }

      if (condition.value <= 0 || condition.value > 100) return null;
      return {
        type: "rankedValues",
        direction: condition.direction,
        mode: "percent",
        value: condition.value,
      };
    }
    case "averageValues":
      if (!AVERAGE_VALUE_OPERATORS.has(condition.operator)) return null;
      return {
        type: "averageValues",
        operator: condition.operator,
      };
    case "formula": {
      const formula = normalizeConditionalFormatFormulaInput(condition.formula, options);
      if (!formula) return null;
      return {
        type: "formula",
        formula,
      };
    }
    case "date": {
      if (!DATE_OPERATORS.has(condition.operator)) return null;
      switch (condition.operator) {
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
          return {
            type: "date",
            operator: condition.operator,
          };
        case "dateIs":
        case "dateBefore":
        case "dateOnOrBefore":
        case "dateAfter":
        case "dateOnOrAfter":
        {
          const value = normalizeDateOperand(condition.value, options);
          if (value === null) return null;
          return {
            type: "date",
            operator: condition.operator,
            value,
          };
        }
      }
    }
  }
}

export function cloneConditionalFormatRule(
  rule: ConditionalFormatRule,
): ConditionalFormatRule {
  return {
    id: rule.id,
    ranges: rule.ranges.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
      ...(range.sheet ? { sheet: range.sheet } : {}),
    })),
    priority: Number.isFinite(rule.priority) ? rule.priority : 0,
    ...(rule.stopIfTrue ? { stopIfTrue: true } : {}),
    condition: cloneCondition(rule.condition),
    format: cloneCellFormat(rule.format) ?? {},
  };
}

export function cloneConditionalFormatRules(
  rules: ConditionalFormatRule[] | undefined,
): ConditionalFormatRule[] {
  return (rules ?? []).map((rule) => cloneConditionalFormatRule(rule));
}

export function normalizeConditionalFormatRule(
  input: ConditionalFormatRuleInput,
  fallbackPriority = 0,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatRule | null {
  const id = input.id?.trim();
  if (!id) return null;

  const ranges = input.ranges
    .map((range) => {
      const bounds = normalizeBounds(range);
      return {
        start: { ...bounds.topLeft },
        end: { ...bounds.bottomRight },
        ...(range.sheet ? { sheet: range.sheet } : {}),
      };
    });
  if (ranges.length === 0) return null;

  const condition = normalizeCondition(input.condition, options);
  if (!condition) return null;

  const format = normalizeCellFormat(input.format)
    ?? (condition.type === "colorScale"
      ? normalizeCellFormat({ bgColor: condition.minColor })
      : condition.type === "dataBar"
        ? {}
        : undefined);
  if (!format) return null;

  return {
    id,
    ranges,
    priority: Number.isFinite(input.priority) ? input.priority! : fallbackPriority,
    ...(input.stopIfTrue ? { stopIfTrue: true } : {}),
    condition,
    format,
  };
}

export function normalizeConditionalFormatRules(
  rules: ConditionalFormatRule[] | undefined,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatRule[] {
  if (!rules) return [];

  return rules
    .map((rule, index) => normalizeConditionalFormatRule(rule, index, options))
    .filter((rule): rule is ConditionalFormatRule => rule !== null)
    .sort((left, right) => left.priority - right.priority)
    .map((rule, index) => ({
      ...rule,
      priority: index,
    }));
}

function getNormalizedConditionalFormatRules(
  rules: ConditionalFormatRule[] | undefined,
): ConditionalFormatRule[] {
  if (!rules?.length) return EMPTY_CONDITIONAL_FORMAT_RULES;

  const cached = normalizedConditionalFormatRulesCache.get(rules);
  if (cached) return cached;

  const normalized = normalizeConditionalFormatRules(rules);
  normalizedConditionalFormatRulesCache.set(rules, normalized);
  return normalized;
}

export function normalizeSheetConditionalFormats(
  sheet: Worksheet,
  options: ConditionalFormatNormalizationOptions = {},
): void {
  const rules = normalizeConditionalFormatRules(sheet.conditionalFormats, options);
  if (rules.length > 0) {
    sheet.conditionalFormats = rules;
  } else {
    delete sheet.conditionalFormats;
  }
}

export function isCoordInConditionalFormatRule(
  rule: ConditionalFormatRule,
  coord: CellCoord,
): boolean {
  return rule.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return (
      coord.row >= bounds.topLeft.row
      && coord.row <= bounds.bottomRight.row
      && coord.col >= bounds.topLeft.col
      && coord.col <= bounds.bottomRight.col
    );
  });
}

function cellValueToComparableNumber(cell: CellData | undefined): number | null {
  const value = cell?.value ?? null;
  if (typeof value === "number") return Number.isFinite(value) ? value : null;
  if (isNumericValue(value)) {
    const numeric = numericToApproxNumber(value);
    return Number.isFinite(numeric) ? numeric : null;
  }
  return null;
}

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

function cellValueToComparableText(cell: CellData | undefined): string {
  const value = cell?.value ?? null;
  if (value === null) return "";
  if (typeof value === "string") return value;
  if (typeof value === "number") return Number.isFinite(value) ? String(value) : "";
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return String(numericToApproxNumber(value));
  if (isError(value)) return value.toString();
  return "";
}

function cellHasComparableContent(cell: CellData | undefined): boolean {
  return cellValueToComparableText(cell).length > 0;
}

function conditionalDuplicateValueKey(cell: CellData | undefined): string | null {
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
  const cached = options.cache?.duplicateValueCounts.get(rule);
  if (cached) return cached;

  const counts = new Map<string, number>();
  const visited = new Set<string>();

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const valueKey = conditionalDuplicateValueKey(sheet.cells[key]);
        if (valueKey === null) continue;
        counts.set(valueKey, (counts.get(valueKey) ?? 0) + 1);
      }
    }
  }

  options.cache?.duplicateValueCounts.set(rule, counts);
  return counts;
}

function evaluateDuplicateValueCondition(
  condition: Extract<ConditionalFormatCondition, { type: "duplicateValues" }>,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  const valueKey = conditionalDuplicateValueKey(sheet.cells[cellKey(coord.row, coord.col)]);
  if (valueKey === null) return false;

  const count = getDuplicateValueCounts(rule, sheet, options).get(valueKey) ?? 0;
  return condition.operator === "duplicate" ? count > 1 : count === 1;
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
  if (options.cache?.colorScaleStats.has(rule)) {
    return options.cache.colorScaleStats.get(rule) ?? null;
  }

  const visited = new Set<string>();
  const values: number[] = [];

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const numeric = cellValueToComparableNumber(sheet.cells[key]);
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

  options.cache?.colorScaleStats.set(rule, stats);
  return stats;
}

function getColorScalePatch(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): CellFormat | undefined {
  if (rule.condition.type !== "colorScale") return undefined;
  if (!isCoordInConditionalFormatRule(rule, coord)) return undefined;

  const numeric = cellValueToComparableNumber(sheet.cells[cellKey(coord.row, coord.col)]);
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
  if (options.cache?.dataBarStats.has(rule)) {
    return options.cache.dataBarStats.get(rule) ?? null;
  }

  const visited = new Set<string>();
  const values: number[] = [];

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const numeric = cellValueToComparableNumber(sheet.cells[key]);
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

  options.cache?.dataBarStats.set(rule, stats);
  return stats;
}

function getDataBarPatch(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): CellFormat | undefined {
  if (rule.condition.type !== "dataBar") return undefined;
  if (!isCoordInConditionalFormatRule(rule, coord)) return undefined;

  const numeric = cellValueToComparableNumber(sheet.cells[cellKey(coord.row, coord.col)]);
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

function getRankedValueCutoff(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): number | null {
  if (rule.condition.type !== "rankedValues") return null;
  if (options.cache?.rankedValueCutoffs.has(rule)) {
    return options.cache.rankedValueCutoffs.get(rule) ?? null;
  }

  const values: number[] = [];
  const visited = new Set<string>();

  for (const range of rule.ranges) {
    const bounds = normalizeBounds(range);
    for (let row = bounds.topLeft.row; row <= bounds.bottomRight.row; row += 1) {
      for (let col = bounds.topLeft.col; col <= bounds.bottomRight.col; col += 1) {
        const key = cellKey(row, col);
        if (visited.has(key)) continue;
        visited.add(key);

        const numeric = cellValueToComparableNumber(sheet.cells[key]);
        if (numeric !== null) values.push(numeric);
      }
    }
  }

  if (values.length === 0) {
    options.cache?.rankedValueCutoffs.set(rule, null);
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
  options.cache?.rankedValueCutoffs.set(rule, cutoff);
  return cutoff;
}

function evaluateRankedValueCondition(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  if (rule.condition.type !== "rankedValues") return false;

  const numeric = cellValueToComparableNumber(sheet.cells[cellKey(coord.row, coord.col)]);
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
  if (options.cache?.averageValues.has(rule)) {
    return options.cache.averageValues.get(rule) ?? null;
  }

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

        const numeric = cellValueToComparableNumber(sheet.cells[key]);
        if (numeric === null) continue;

        sum += numeric;
        count += 1;
      }
    }
  }

  const average = count > 0 ? sum / count : null;
  options.cache?.averageValues.set(rule, average);
  return average;
}

function evaluateAverageValueCondition(
  condition: Extract<ConditionalFormatCondition, { type: "averageValues" }>,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  const numeric = cellValueToComparableNumber(sheet.cells[cellKey(coord.row, coord.col)]);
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

function cellValueToComparableDateSerial(cell: CellData | undefined): number | null {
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
  cell: CellData | undefined,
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

function shiftFormulaRef(ref: CellRef, rowOffset: number, colOffset: number): CellRef {
  return {
    ...ref,
    row: ref.absRow ? ref.row : ref.row + rowOffset,
    col: ref.absCol ? ref.col : ref.col + colOffset,
  };
}

function shiftFormulaAst(node: ASTNode, rowOffset: number, colOffset: number): ASTNode {
  switch (node.type) {
    case "cellRef":
      return {
        ...node,
        ref: shiftFormulaRef(node.ref, rowOffset, colOffset),
      };
    case "range":
      return {
        ...node,
        start: shiftFormulaRef(node.start, rowOffset, colOffset),
        end: shiftFormulaRef(node.end, rowOffset, colOffset),
      };
    case "referenceRange":
      return {
        ...node,
        start: shiftFormulaRef(node.start, rowOffset, colOffset),
        end: shiftFormulaAst(node.end, rowOffset, colOffset),
      };
    case "binaryOp":
      return {
        ...node,
        left: shiftFormulaAst(node.left, rowOffset, colOffset),
        right: shiftFormulaAst(node.right, rowOffset, colOffset),
      };
    case "unaryOp":
    case "postfixOp":
      return {
        ...node,
        operand: shiftFormulaAst(node.operand, rowOffset, colOffset),
      };
    case "functionCall":
      return {
        ...node,
        args: node.args.map((arg) => shiftFormulaAst(arg, rowOffset, colOffset)),
      };
    case "call":
      return {
        ...node,
        callee: shiftFormulaAst(node.callee, rowOffset, colOffset),
        args: node.args.map((arg) => shiftFormulaAst(arg, rowOffset, colOffset)),
      };
    case "arrayConstant":
      return {
        ...node,
        rows: node.rows.map((row) =>
          row.map((element) => shiftFormulaAst(element, rowOffset, colOffset))),
      };
    case "number":
    case "string":
    case "boolean":
    case "error":
    case "omitted":
    case "name":
      return node;
  }
}

function getFormulaRuleAnchor(rule: ConditionalFormatRule): CellCoord {
  const firstRange = rule.ranges[0];
  if (!firstRange) return { row: 0, col: 0 };
  return normalizeBounds(firstRange).topLeft;
}

function buildFormulaSheetMaps(
  sheet: Worksheet,
  options: ConditionalFormatEvaluationOptions,
): {
  sheets: Record<string, Worksheet>;
  sheetIdToName: Record<string, string>;
  sheetNameToId: Record<string, string>;
} {
  const sheets = options.sheets ?? { [sheet.id]: sheet };
  const sheetOrder = options.sheetOrder ?? [sheet.id];
  const sheetIdToName: Record<string, string> = {};
  const sheetNameToId: Record<string, string> = {};

  for (const sheetId of sheetOrder) {
    const targetSheet = sheets[sheetId];
    if (!targetSheet) continue;
    sheetIdToName[sheetId] = targetSheet.name;
    sheetNameToId[targetSheet.name] = sheetId;
    sheetNameToId[sheetId] = sheetId;
  }

  return { sheets, sheetIdToName, sheetNameToId };
}

function buildConditionalFormulaEvalContext(
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): EvalContext {
  const { sheets, sheetIdToName, sheetNameToId } = buildFormulaSheetMaps(sheet, options);
  const namedRanges = options.namedRanges ?? {};
  const numeric = options.numeric ?? numberBackend;
  const currentSheetName = sheetIdToName[sheet.id] ?? sheet.name;
  const evaluationNow = options.now ?? new Date();

  const ctx: EvalContext = {
    currentSheet: currentSheetName,
    currentCell: coord,
    numeric,
    locale: options.locale,
    dateOrderPreference: options.dateOrderPreference ?? "browser",
    decimalSeparator: options.decimalSeparator,
    thousandsSeparator: options.thousandsSeparator,
    now: evaluationNow,
    functionRegistry: options.functionRegistry,
    resolveDefinedName(name: string) {
      return resolveNamedRangeFormulaResult(
        namedRanges[normalizeNamedRangeKey(name)],
        sheets,
        (sheetName, startRow, startCol, endRow, endCol) =>
          ctx.getRangeValues(sheetName, startRow, startCol, endRow, endCol),
      );
    },
    getCellValue(sheetName: string, row: number, col: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const targetSheet = sheets[sheetId];
      if (!targetSheet || row < 0 || col < 0) return new SpreadsheetError(ErrorType.REF);
      const cell = targetSheet.cells[cellKey(row, col)];
      return cell?.value ?? null;
    },
    getCellInput(sheetName: string, row: number, col: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const targetSheet = sheets[sheetId];
      if (!targetSheet || row < 0 || col < 0) return null;
      const cell = targetSheet.cells[cellKey(row, col)];
      return cell?.input ?? null;
    },
    isRowFiltered(sheetName: string, row: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      return !!sheets[sheetId]?.filteredRows?.[row];
    },
    isRowManuallyHidden(sheetName: string, row: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      return !!sheets[sheetId]?.hiddenRows?.[row];
    },
    getRangeValues(sheetName: string, startRow: number, startCol: number, endRow: number, endCol: number) {
      const sheetId = sheetNameToId[sheetName] ?? sheetName;
      const targetSheet = sheets[sheetId];
      if (!targetSheet || startRow < 0 || startCol < 0 || endRow < 0 || endCol < 0) return [];
      const result: CellData["value"][][] = [];
      for (let row = startRow; row <= endRow; row++) {
        const values: CellData["value"][] = [];
        for (let col = startCol; col <= endCol; col++) {
          const cell = targetSheet.cells[cellKey(row, col)];
          values.push(cell?.value ?? null);
        }
        result.push(values);
      }
      return result;
    },
  };

  return ctx;
}

function evaluateConditionalFormula(
  formula: string,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): FormulaResult | null {
  const expression = getFormulaExpression(formula);
  if (!expression) return null;
  const astCache = getConditionalFormulaAstCache(options.functionRegistry);

  if (!astCache.has(expression)) {
    if (astCache.size > CONDITIONAL_FORMULA_AST_CACHE_LIMIT) {
      astCache.clear();
    }
    try {
      astCache.set(expression, parse(tokenize(expression), {
        functionRegistry: options.functionRegistry,
      }));
    } catch {
      astCache.set(expression, null);
    }
  }

  const ast = astCache.get(expression);
  if (!ast) {
    return null;
  }

  const anchor = getFormulaRuleAnchor(rule);
  const shiftedAst = shiftFormulaAst(ast, coord.row - anchor.row, coord.col - anchor.col);
  return evaluate(shiftedAst, buildConditionalFormulaEvalContext(sheet, coord, options));
}

function evaluateFormulaCondition(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): boolean {
  const result = evaluateConditionalFormula(
    rule.condition.type === "formula" ? rule.condition.formula : "",
    rule,
    sheet,
    coord,
    options,
  );
  if (result === null || isError(result)) return false;
  return isTruthyValue(result, options.numeric ?? numberBackend);
}

function evaluateFormulaOperandScalar(
  operand: ConditionalFormatFormulaOperand,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): CellData["value"] | undefined {
  const result = evaluateConditionalFormula(operand.formula, rule, sheet, coord, options);
  if (result === null) return undefined;
  const scalar = isArrayLikeValue(result)
    ? getArrayLikeTopLeftValue(result)
    : materializeFormulaResult(result);
  return isError(scalar) ? undefined : scalar;
}

function evaluateNumberOperand(
  operand: ConditionalFormatNumberOperand,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): number | null {
  if (typeof operand === "number") return Number.isFinite(operand) ? operand : null;
  const scalar = evaluateFormulaOperandScalar(operand, rule, sheet, coord, options);
  if (scalar === undefined) return null;
  const numeric = coerceScalarToNumeric(scalar, options.numeric ?? numberBackend);
  return isError(numeric) ? null : numericToApproxNumber(numeric);
}

function evaluateTextOperand(
  operand: ConditionalFormatTextOperand,
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions,
): string | null {
  if (typeof operand === "string") return operand;
  const scalar = evaluateFormulaOperandScalar(operand, rule, sheet, coord, options);
  if (scalar === undefined) return null;
  return coerceScalarToText(scalar, options.numeric ?? numberBackend);
}

export function evaluateConditionalFormatRule(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): boolean {
  if (!isCoordInConditionalFormatRule(rule, coord)) return false;

  const cell = sheet.cells[cellKey(coord.row, coord.col)];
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
      const text = cellValueToComparableText(cell).toLowerCase();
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
          return !cellHasComparableContent(cell);
        case "nonBlank":
          return cellHasComparableContent(cell);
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

export function getConditionalFormatPatch(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  if (!sheet?.conditionalFormats?.length) return undefined;

  const patch: Partial<CellFormat> = {};
  const assignedKeys = new Set<keyof CellFormat>();

  for (const rule of getNormalizedConditionalFormatRules(sheet.conditionalFormats)) {
    const rulePatch = rule.condition.type === "colorScale"
      ? getColorScalePatch(rule, sheet, coord, options)
      : rule.condition.type === "dataBar"
        ? getDataBarPatch(rule, sheet, coord, options)
        : evaluateConditionalFormatRule(rule, sheet, coord, options)
          ? rule.format
          : undefined;
    if (!rulePatch) continue;

    for (const key of CONDITIONAL_FORMAT_KEYS) {
      if (assignedKeys.has(key)) continue;
      const value = rulePatch[key];
      if (value === undefined) continue;
      (patch as Record<keyof CellFormat, CellFormat[keyof CellFormat] | undefined>)[key] = value;
      assignedKeys.add(key);
    }

    if (rule.stopIfTrue) break;
  }

  return normalizeCellFormat(patch);
}

export function getEffectiveCellFormat(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  baseFormat?: CellFormat,
  options: ConditionalFormatEvaluationOptions = {},
): CellFormat | undefined {
  const patch = getConditionalFormatPatch(sheet, coord, options);
  return patch ? mergeCellFormats(baseFormat, patch) : baseFormat;
}

export function getEffectiveCellData(
  sheet: Worksheet | undefined,
  coord: CellCoord,
  options: ConditionalFormatEvaluationOptions = {},
): CellData | undefined {
  const cell = sheet?.cells[cellKey(coord.row, coord.col)];
  const patch = getConditionalFormatPatch(sheet, coord, options);

  if (!cell) {
    return patch ? { input: "", value: null, format: patch } : undefined;
  }

  if (!patch) return cell;

  return {
    ...cell,
    format: mergeCellFormats(cell.format, patch),
  };
}

export interface ConditionalFormatService extends ConditionalFormatStorageService {
  createEvaluationCache: typeof createConditionalFormatEvaluationCache;
  evaluateRule: typeof evaluateConditionalFormatRule;
  getPatch: typeof getConditionalFormatPatch;
  getEffectiveFormat: typeof getEffectiveCellFormat;
  getEffectiveData: typeof getEffectiveCellData;
}

export interface ConditionalFormatPack {
  id: string;
  service: ConditionalFormatService;
}

export const STANDARD_CONDITIONAL_FORMAT_SERVICE: ConditionalFormatService = {
  normalizeFormulaInput: normalizeConditionalFormatFormulaInput,
  normalizeRule: normalizeConditionalFormatRule,
  normalizeRules: normalizeConditionalFormatRules,
  normalizeSheet: normalizeSheetConditionalFormats,
  createEvaluationCache: createConditionalFormatEvaluationCache,
  evaluateRule: evaluateConditionalFormatRule,
  getPatch: getConditionalFormatPatch,
  getEffectiveFormat: getEffectiveCellFormat,
  getEffectiveData: getEffectiveCellData,
};

export const STANDARD_CONDITIONAL_FORMAT_PACK: ConditionalFormatPack = {
  id: "standard",
  service: STANDARD_CONDITIONAL_FORMAT_SERVICE,
};
