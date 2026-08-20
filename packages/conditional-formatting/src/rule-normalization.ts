import { normalizeBounds } from "@msheet/core/bounds";
import {
  cloneCellFormat,
  normalizeCellFormat,
} from "@msheet/core/cell-format";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type {
  CellCoord,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatFormulaOperand,
  ConditionalFormatIconSetThreshold,
  ConditionalFormatNumberOperand,
  ConditionalFormatRule,
  ConditionalFormatTextOperand,
  Worksheet,
} from "@msheet/core/types";
import { parse } from "@msheet/formula/parser";
import { tokenize } from "@msheet/formula/tokenizer";
import {
  AVERAGE_VALUE_OPERATORS,
  BLANK_OPERATORS,
  CELL_VALUE_OPERATORS,
  CONDITIONAL_FORMAT_ICON_SET_IDS,
  DATE_OPERATORS,
  DEFAULT_DATA_BAR_AXIS_COLOR,
  DEFAULT_DATA_BAR_NEGATIVE_COLOR,
  DUPLICATE_VALUE_OPERATORS,
  ERROR_OPERATORS,
  RANKED_VALUE_DIRECTIONS,
  RANKED_VALUE_MODES,
  TEXT_OPERATORS,
} from "./constants";
import {
  getFormulaExpression,
  normalizeFormulaInput,
} from "./formula-input";
import type {
  ConditionalFormatNormalizationOptions,
  ConditionalFormatRuleInput,
} from "./types";

const EMPTY_CONDITIONAL_FORMAT_RULES: ConditionalFormatRule[] = [];
const normalizedConditionalFormatRulesCache = new WeakMap<
  ConditionalFormatRule[],
  ConditionalFormatRule[]
>();

export function normalizeConditionalFormatFormulaInput(
  formula: string,
  options: Pick<ConditionalFormatNormalizationOptions, "functionRegistry"> = {},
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

function cloneIconSetThreshold(
  threshold: ConditionalFormatIconSetThreshold,
): ConditionalFormatIconSetThreshold {
  const inclusive = threshold.inclusive === false ? { inclusive: false as const } : {};
  return {
    type: threshold.type,
    value: cloneNumberOperand(threshold.value),
    ...inclusive,
  } as ConditionalFormatIconSetThreshold;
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

function normalizeIconSetThreshold(
  threshold: ConditionalFormatIconSetThreshold | undefined,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatIconSetThreshold | null {
  if (!threshold) return null;
  const inclusive = threshold.inclusive === false ? { inclusive: false as const } : {};
  switch (threshold.type) {
    case "number": {
      const value = normalizeNumberOperand(threshold.value, options);
      return value === null ? null : { type: "number", value, ...inclusive };
    }
    case "percent":
    case "percentile": {
      const value = normalizeNumberOperand(threshold.value, options);
      if (value === null) return null;
      return typeof value !== "number" || (value >= 0 && value <= 100)
        ? { type: threshold.type, value, ...inclusive }
        : null;
    }
    case "formula": {
      const value = normalizeFormulaOperand(threshold.value, options);
      return value ? { type: "formula", value, ...inclusive } : null;
    }
  }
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
    case "iconSet":
      return {
        type: "iconSet",
        iconSet: condition.iconSet,
        thresholds: [
          cloneIconSetThreshold(condition.thresholds[0]),
          cloneIconSetThreshold(condition.thresholds[1]),
        ],
        ...(condition.reverse ? { reverse: true } : {}),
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
    case "iconSet": {
      if (!CONDITIONAL_FORMAT_ICON_SET_IDS.has(condition.iconSet)) return null;
      if (!Array.isArray(condition.thresholds) || condition.thresholds.length !== 2) return null;
      const low = normalizeIconSetThreshold(condition.thresholds[0], options);
      const high = normalizeIconSetThreshold(condition.thresholds[1], options);
      if (!low || !high) return null;
      if (
        low.type !== "formula"
        && high.type !== "formula"
        && low.type === high.type
        && low.value > high.value
      ) return null;
      return {
        type: "iconSet",
        iconSet: condition.iconSet,
        thresholds: [low, high],
        ...(condition.reverse ? { reverse: true } : {}),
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
    ...(rule.scope
      ? {
          scope: {
            kind: "pivotTableValues",
            pivotTableId: rule.scope.pivotTableId,
            measureId: rule.scope.measureId,
          },
        }
      : {}),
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
  const scope = normalizeConditionalFormatPivotScope(input.scope);
  if (ranges.length === 0 && !scope) return null;

  const condition = normalizeCondition(input.condition, options);
  if (!condition) return null;

  const format = normalizeCellFormat(input.format)
    ?? (condition.type === "colorScale"
      ? normalizeCellFormat({ bgColor: condition.minColor })
      : condition.type === "dataBar" || condition.type === "iconSet"
        ? {}
        : undefined);
  if (!format) return null;

  return {
    id,
    ranges,
    priority: Number.isFinite(input.priority) ? input.priority! : fallbackPriority,
    ...(input.stopIfTrue ? { stopIfTrue: true } : {}),
    ...(scope ? { scope } : {}),
    condition,
    format,
  };
}

function normalizeConditionalFormatPivotScope(
  scope: ConditionalFormatRuleInput["scope"],
): ConditionalFormatRule["scope"] | undefined {
  if (
    scope?.kind !== "pivotTableValues"
    || typeof scope.pivotTableId !== "string"
    || scope.pivotTableId.trim().length === 0
    || typeof scope.measureId !== "string"
    || scope.measureId.trim().length === 0
  ) {
    return undefined;
  }
  return {
    kind: "pivotTableValues",
    pivotTableId: scope.pivotTableId.trim(),
    measureId: scope.measureId.trim(),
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

export function getNormalizedConditionalFormatRules(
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
