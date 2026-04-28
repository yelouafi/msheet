import { cellKey } from "./core/cell-address";
import type {
  CellCoord,
  CellData,
  CellFormat,
  ConditionalFormatBlankOperator,
  ConditionalFormatCellValueOperator,
  ConditionalFormatCondition,
  ConditionalFormatRule,
  ConditionalFormatTextOperator,
  Worksheet,
} from "./core/types";
import { isError } from "./core/errors";
import {
  cloneCellFormat,
  mergeCellFormats,
  normalizeCellFormat,
} from "./cell-format";
import { normalizeBounds } from "./merge-model";
import { isNumericValue, numericToApproxNumber } from "./numeric";

export interface ConditionalFormatRuleInput {
  id?: string;
  ranges: ConditionalFormatRule["ranges"];
  priority?: number;
  stopIfTrue?: boolean;
  condition: ConditionalFormatCondition;
  format: Partial<CellFormat>;
}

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
const NUMBER_COMPARISON_EPSILON = 1e-9;

function cloneCondition(condition: ConditionalFormatCondition): ConditionalFormatCondition {
  switch (condition.type) {
    case "cellValue": {
      switch (condition.operator) {
        case "between":
        case "notBetween":
          return {
            type: "cellValue",
            operator: condition.operator,
            value: condition.value,
            value2: condition.value2,
          };
        default:
          return {
            type: "cellValue",
            operator: condition.operator,
            value: condition.value,
          };
      }
    }
    case "text":
      return {
        type: "text",
        operator: condition.operator,
        value: condition.value,
      };
    case "blank":
      return {
        type: "blank",
        operator: condition.operator,
      };
  }
}

function normalizeCondition(
  condition: ConditionalFormatCondition,
): ConditionalFormatCondition | null {
  switch (condition.type) {
    case "cellValue": {
      if (!CELL_VALUE_OPERATORS.has(condition.operator)) return null;
      if (!Number.isFinite(condition.value)) return null;
      switch (condition.operator) {
        case "between":
        case "notBetween": {
          if (!Number.isFinite(condition.value2)) return null;
          const low = Math.min(condition.value, condition.value2);
          const high = Math.max(condition.value, condition.value2);
          return {
            type: "cellValue",
            operator: condition.operator,
            value: low,
            value2: high,
          };
        }
        default:
          return {
            type: "cellValue",
            operator: condition.operator,
            value: condition.value,
          };
      }
    }
    case "text": {
      if (!TEXT_OPERATORS.has(condition.operator)) return null;
      const value = condition.value.trim();
      if (value.length === 0) return null;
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
  return normalizeConditionalFormatRules(rules);
}

export function normalizeConditionalFormatRule(
  input: ConditionalFormatRuleInput,
  fallbackPriority = 0,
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

  const condition = normalizeCondition(input.condition);
  if (!condition) return null;

  const format = normalizeCellFormat(input.format);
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
): ConditionalFormatRule[] {
  if (!rules) return [];

  return rules
    .map((rule, index) => normalizeConditionalFormatRule(rule, index))
    .filter((rule): rule is ConditionalFormatRule => rule !== null)
    .sort((left, right) => left.priority - right.priority)
    .map((rule, index) => ({
      ...rule,
      priority: index,
    }));
}

export function normalizeSheetConditionalFormats(sheet: Worksheet): void {
  const rules = normalizeConditionalFormatRules(sheet.conditionalFormats);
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
  if (isNumericValue(value)) return numericToApproxNumber(value);
  return null;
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

export function evaluateConditionalFormatRule(
  rule: ConditionalFormatRule,
  sheet: Worksheet,
  coord: CellCoord,
): boolean {
  if (!isCoordInConditionalFormatRule(rule, coord)) return false;

  const cell = sheet.cells[cellKey(coord.row, coord.col)];
  switch (rule.condition.type) {
    case "cellValue": {
      const numeric = cellValueToComparableNumber(cell);
      if (numeric === null) return false;
      switch (rule.condition.operator) {
        case "greaterThan":
          return numeric > rule.condition.value;
        case "greaterThanOrEqual":
          return numeric >= rule.condition.value;
        case "lessThan":
          return numeric < rule.condition.value;
        case "lessThanOrEqual":
          return numeric <= rule.condition.value;
        case "equalTo":
          return Math.abs(numeric - rule.condition.value) <= NUMBER_COMPARISON_EPSILON;
        case "notEqualTo":
          return Math.abs(numeric - rule.condition.value) > NUMBER_COMPARISON_EPSILON;
        case "between":
          return numeric >= rule.condition.value && numeric <= rule.condition.value2;
        case "notBetween":
          return numeric < rule.condition.value || numeric > rule.condition.value2;
      }
    }
    case "text": {
      const text = cellValueToComparableText(cell).toLowerCase();
      const value = rule.condition.value.toLowerCase();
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
  }
}

export function getConditionalFormatPatch(
  sheet: Worksheet | undefined,
  coord: CellCoord,
): CellFormat | undefined {
  if (!sheet?.conditionalFormats?.length) return undefined;

  const patch: Partial<CellFormat> = {};
  const assignedKeys = new Set<keyof CellFormat>();

  for (const rule of normalizeConditionalFormatRules(sheet.conditionalFormats)) {
    if (!evaluateConditionalFormatRule(rule, sheet, coord)) continue;

    for (const key of CONDITIONAL_FORMAT_KEYS) {
      if (assignedKeys.has(key)) continue;
      const value = rule.format[key];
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
): CellFormat | undefined {
  return mergeCellFormats(
    baseFormat,
    getConditionalFormatPatch(sheet, coord),
  );
}

export function getEffectiveCellData(
  sheet: Worksheet | undefined,
  coord: CellCoord,
): CellData | undefined {
  const cell = sheet?.cells[cellKey(coord.row, coord.col)];
  const format = getEffectiveCellFormat(sheet, coord, cell?.format);

  if (!cell) {
    return format ? { input: "", value: null, format } : undefined;
  }

  return {
    ...cell,
    format,
  };
}
