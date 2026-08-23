import { normalizeCellFormat } from "@msheet/core/cell-format";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type {
  CellFormat,
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatDataBarStop,
  ConditionalFormatFormulaOperand,
  ConditionalFormatIconSetThreshold,
  ConditionalFormatNumberOperand,
  ConditionalFormatTextOperand,
} from "@msheet/core/types";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";
import { normalizeConditionalFormatFormulaInput } from "@msheet/conditional-formatting";

export function isConditionalFormatFormulaOperand(
  operand: unknown,
): operand is ConditionalFormatFormulaOperand {
  return (
    typeof operand === "object"
    && operand !== null
    && (operand as { kind?: unknown }).kind === "formula"
    && typeof (operand as { formula?: unknown }).formula === "string"
  );
}

function isValidConditionalFormatFormulaOperand(
  operand: ConditionalFormatFormulaOperand,
  functionRegistry?: FormulaFunctionRegistryReadView,
): boolean {
  return normalizeConditionalFormatFormulaInput(operand.formula, {
    functionRegistry,
  }) !== null;
}

function isValidConditionalFormatNumberOperand(
  operand: ConditionalFormatNumberOperand,
  functionRegistry?: FormulaFunctionRegistryReadView,
): boolean {
  if (typeof operand === "number") return Number.isFinite(operand);
  return (
    isConditionalFormatFormulaOperand(operand)
    && isValidConditionalFormatFormulaOperand(operand, functionRegistry)
  );
}

function isValidConditionalFormatTextOperand(
  operand: ConditionalFormatTextOperand,
  functionRegistry?: FormulaFunctionRegistryReadView,
): boolean {
  if (typeof operand === "string") return operand.trim().length > 0;
  return (
    isConditionalFormatFormulaOperand(operand)
    && isValidConditionalFormatFormulaOperand(operand, functionRegistry)
  );
}

function isValidConditionalFormatColorScaleStop(
  stop: ConditionalFormatColorScaleStop | undefined,
  allowedAutoTypes: ReadonlySet<
    Extract<ConditionalFormatColorScaleStop["type"], "min" | "mid" | "max">
  >,
  functionRegistry?: FormulaFunctionRegistryReadView,
): boolean {
  if (!stop) return true;
  switch (stop.type) {
    case "min":
    case "mid":
    case "max":
      return allowedAutoTypes.has(stop.type);
    case "number":
      return Number.isFinite(stop.value);
    case "percent":
    case "percentile":
      return Number.isFinite(stop.value) && stop.value >= 0 && stop.value <= 100;
    case "formula":
      return isValidConditionalFormatFormulaOperand(stop.value, functionRegistry);
  }
}

function isValidConditionalFormatDataBarStop(
  stop: ConditionalFormatDataBarStop | undefined,
  allowedAutoTypes: ReadonlySet<Extract<ConditionalFormatDataBarStop["type"], "min" | "max">>,
  functionRegistry?: FormulaFunctionRegistryReadView,
): boolean {
  if (!stop) return true;
  switch (stop.type) {
    case "min":
    case "max":
      return allowedAutoTypes.has(stop.type);
    case "number":
      return Number.isFinite(stop.value);
    case "percent":
    case "percentile":
      return Number.isFinite(stop.value) && stop.value >= 0 && stop.value <= 100;
    case "formula":
      return isValidConditionalFormatFormulaOperand(stop.value, functionRegistry);
  }
}

function isValidConditionalFormatIconSetThreshold(
  threshold: ConditionalFormatIconSetThreshold,
  functionRegistry?: FormulaFunctionRegistryReadView,
): boolean {
  switch (threshold.type) {
    case "number":
      return isValidConditionalFormatNumberOperand(threshold.value, functionRegistry);
    case "percent":
    case "percentile":
      return isValidConditionalFormatNumberOperand(threshold.value, functionRegistry)
        && (typeof threshold.value !== "number"
          || (threshold.value >= 0 && threshold.value <= 100));
    case "formula":
      return isValidConditionalFormatFormulaOperand(threshold.value, functionRegistry);
  }
}

export function normalizeConditionalFormatRuleFormat(
  condition: ConditionalFormatCondition,
  format: Partial<CellFormat>,
): CellFormat | undefined {
  const normalizedFormat = normalizeCellFormat(format);
  if (normalizedFormat) return normalizedFormat;
  if (condition.type === "dataBar" || condition.type === "iconSet") return {};
  if (condition.type !== "colorScale") return undefined;

  const minColor = normalizeDocumentColor(condition.minColor);
  return minColor ? { bgColor: minColor } : undefined;
}

export function isValidConditionalFormatCondition(
  condition: ConditionalFormatCondition,
  functionRegistry?: FormulaFunctionRegistryReadView,
): boolean {
  switch (condition.type) {
    case "cellValue":
      if (!isValidConditionalFormatNumberOperand(condition.value, functionRegistry)) return false;
      if (condition.operator === "between" || condition.operator === "notBetween") {
        return isValidConditionalFormatNumberOperand(condition.value2, functionRegistry);
      }
      return true;
    case "text":
      return isValidConditionalFormatTextOperand(condition.value, functionRegistry);
    case "blank":
      return condition.operator === "blank" || condition.operator === "nonBlank";
    case "error":
      return condition.operator === "error" || condition.operator === "nonError";
    case "duplicateValues":
      return condition.operator === "duplicate" || condition.operator === "unique";
    case "colorScale":
      return !!normalizeDocumentColor(condition.minColor)
        && isValidConditionalFormatColorScaleStop(condition.min, new Set(["min"]), functionRegistry)
        && (condition.midColor === undefined || !!normalizeDocumentColor(condition.midColor))
        && (condition.midColor === undefined
          ? condition.mid === undefined
          : isValidConditionalFormatColorScaleStop(condition.mid, new Set(["mid"]), functionRegistry))
        && isValidConditionalFormatColorScaleStop(condition.max, new Set(["max"]), functionRegistry)
        && !!normalizeDocumentColor(condition.maxColor);
    case "dataBar":
      return !!normalizeDocumentColor(condition.color)
        && (condition.negativeColor === undefined || !!normalizeDocumentColor(condition.negativeColor))
        && (condition.axisColor === undefined || !!normalizeDocumentColor(condition.axisColor))
        && isValidConditionalFormatDataBarStop(condition.min, new Set(["min"]), functionRegistry)
        && isValidConditionalFormatDataBarStop(condition.max, new Set(["max"]), functionRegistry);
    case "iconSet":
      return (condition.iconSet === "3Arrows"
          || condition.iconSet === "3ArrowsGray"
          || condition.iconSet === "3TrafficLights1"
          || condition.iconSet === "3TrafficLights2")
        && Array.isArray(condition.thresholds)
        && condition.thresholds.length === 2
        && isValidConditionalFormatIconSetThreshold(condition.thresholds[0], functionRegistry)
        && isValidConditionalFormatIconSetThreshold(condition.thresholds[1], functionRegistry);
    case "rankedValues":
      if (condition.direction !== "top" && condition.direction !== "bottom") return false;
      if (condition.mode === "count") {
        return Number.isInteger(condition.value) && condition.value >= 1;
      }
      if (condition.mode === "percent") {
        return Number.isFinite(condition.value) && condition.value > 0 && condition.value <= 100;
      }
      return false;
    case "averageValues":
      return condition.operator === "aboveAverage"
        || condition.operator === "belowAverage"
        || condition.operator === "atOrAboveAverage"
        || condition.operator === "atOrBelowAverage";
    case "formula":
      return normalizeConditionalFormatFormulaInput(condition.formula, {
        functionRegistry,
      }) !== null;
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
          return true;
        default:
          return isValidConditionalFormatNumberOperand(condition.value, functionRegistry);
      }
  }
}
