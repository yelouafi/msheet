import { doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type {
  CellCoord,
  DataValidationMessage,
  DataValidationRule,
  SelectionRange,
} from "@msheet/core/types";

export interface DataValidationRuleInput {
  id?: string;
  ranges: readonly SelectionRange[];
  condition: {
    kind: "list";
    values: readonly string[];
  };
  invalidBehavior?: DataValidationRule["invalidBehavior"];
  allowBlank?: boolean;
  inputMessage?: DataValidationMessage;
  errorMessage?: DataValidationMessage;
}

export interface DataValidationCheckResult {
  valid: boolean;
  rule: DataValidationRule | null;
  behavior?: DataValidationRule["invalidBehavior"];
  message?: DataValidationMessage;
}

function subtractBounds(
  source: RectBounds,
  clipped: RectBounds,
): RectBounds[] {
  const left = Math.max(source.topLeft.col, clipped.topLeft.col);
  const right = Math.min(source.bottomRight.col, clipped.bottomRight.col);
  const top = Math.max(source.topLeft.row, clipped.topLeft.row);
  const bottom = Math.min(source.bottomRight.row, clipped.bottomRight.row);
  if (left > right || top > bottom) return [source];

  const remaining: RectBounds[] = [];
  if (source.topLeft.row < top) {
    remaining.push({
      topLeft: { row: source.topLeft.row, col: source.topLeft.col },
      bottomRight: { row: top - 1, col: source.bottomRight.col },
    });
  }
  if (bottom < source.bottomRight.row) {
    remaining.push({
      topLeft: { row: bottom + 1, col: source.topLeft.col },
      bottomRight: { row: source.bottomRight.row, col: source.bottomRight.col },
    });
  }
  if (source.topLeft.col < left) {
    remaining.push({
      topLeft: { row: top, col: source.topLeft.col },
      bottomRight: { row: bottom, col: left - 1 },
    });
  }
  if (right < source.bottomRight.col) {
    remaining.push({
      topLeft: { row: top, col: right + 1 },
      bottomRight: { row: bottom, col: source.bottomRight.col },
    });
  }
  return remaining;
}

function cloneMessage(message: DataValidationMessage | undefined): DataValidationMessage | undefined {
  if (!message) return undefined;
  return {
    ...(message.title !== undefined ? { title: message.title } : {}),
    ...(message.message !== undefined ? { message: message.message } : {}),
  };
}

function cloneRange(range: SelectionRange): SelectionRange {
  return {
    start: { ...range.start },
    end: { ...range.end },
  };
}

export function cloneDataValidationRule(rule: DataValidationRule): DataValidationRule {
  return {
    id: rule.id,
    ranges: rule.ranges.map(cloneRange),
    condition: {
      kind: "list",
      values: [...rule.condition.values],
    },
    invalidBehavior: rule.invalidBehavior,
    allowBlank: rule.allowBlank,
    ...(rule.inputMessage ? { inputMessage: cloneMessage(rule.inputMessage) } : {}),
    ...(rule.errorMessage ? { errorMessage: cloneMessage(rule.errorMessage) } : {}),
  };
}

export function cloneDataValidationRules(
  rules: readonly DataValidationRule[] | undefined,
): DataValidationRule[] | undefined {
  return rules && rules.length > 0 ? rules.map(cloneDataValidationRule) : undefined;
}

function isValidCoord(coord: CellCoord): boolean {
  return Number.isInteger(coord.row)
    && Number.isInteger(coord.col)
    && coord.row >= 0
    && coord.col >= 0;
}

function normalizeRanges(ranges: readonly SelectionRange[]): SelectionRange[] {
  return ranges.flatMap((range) => {
    if (!isValidCoord(range.start) || !isValidCoord(range.end)) return [];
    const bounds = normalizeBounds(range);
    return [{
      start: { ...bounds.topLeft },
      end: { ...bounds.bottomRight },
    }];
  });
}

function normalizeValues(values: readonly string[]): string[] {
  const seen = new Set<string>();
  const normalized: string[] = [];
  for (const value of values) {
    if (typeof value !== "string" || value.trim() === "") continue;
    const key = value.trim().toLocaleLowerCase();
    if (seen.has(key)) continue;
    seen.add(key);
    normalized.push(value);
  }
  return normalized;
}

export function normalizeDataValidationRule(
  input: DataValidationRuleInput,
  fallbackId = "dv-1",
): DataValidationRule | null {
  const ranges = normalizeRanges(input.ranges);
  const values = normalizeValues(input.condition.values);
  if (ranges.length === 0 || values.length === 0) return null;

  return {
    id: input.id?.trim() || fallbackId,
    ranges,
    condition: { kind: "list", values },
    invalidBehavior: input.invalidBehavior ?? "reject",
    allowBlank: input.allowBlank ?? true,
    ...(input.inputMessage ? { inputMessage: cloneMessage(input.inputMessage) } : {}),
    ...(input.errorMessage ? { errorMessage: cloneMessage(input.errorMessage) } : {}),
  };
}

export function normalizeDataValidationRules(
  rules: readonly DataValidationRule[] | undefined,
): DataValidationRule[] | undefined {
  if (!rules || rules.length === 0) return undefined;
  const normalized = rules.flatMap((rule, index) => {
    const next = normalizeDataValidationRule(rule, rule.id || `dv-${index + 1}`);
    return next ? [next] : [];
  });
  return normalized.length > 0 ? normalized : undefined;
}

export function isCoordInDataValidationRule(
  rule: DataValidationRule,
  coord: CellCoord,
): boolean {
  return rule.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return coord.row >= bounds.topLeft.row
      && coord.row <= bounds.bottomRight.row
      && coord.col >= bounds.topLeft.col
      && coord.col <= bounds.bottomRight.col;
  });
}

export function dataValidationRulesIntersectRanges(
  rules: readonly DataValidationRule[] | undefined,
  ranges: readonly SelectionRange[],
): boolean {
  if (!rules || rules.length === 0 || ranges.length === 0) return false;
  const selectionBounds = ranges.map(normalizeBounds);
  return rules.some((rule) => rule.ranges.some((range) => {
    const ruleBounds = normalizeBounds(range);
    return selectionBounds.some((selection) => doBoundsIntersect(ruleBounds, selection));
  }));
}

export function getDataValidationRuleForCoord(
  rules: readonly DataValidationRule[] | undefined,
  coord: CellCoord,
): DataValidationRule | null {
  if (!rules) return null;
  for (let index = rules.length - 1; index >= 0; index -= 1) {
    const rule = rules[index];
    if (rule && isCoordInDataValidationRule(rule, coord)) return rule;
  }
  return null;
}

export function subtractDataValidationRuleRanges(
  rule: DataValidationRule,
  ranges: readonly SelectionRange[],
): DataValidationRule | null {
  let remaining = rule.ranges.map(normalizeBounds);
  for (const range of ranges) {
    const clipped = normalizeBounds(range);
    remaining = remaining.flatMap((candidate) => subtractBounds(candidate, clipped));
    if (remaining.length === 0) break;
  }
  return remaining.length > 0
    ? {
        ...cloneDataValidationRule(rule),
        ranges: remaining.map((bounds) => ({
          start: { ...bounds.topLeft },
          end: { ...bounds.bottomRight },
        })),
      }
    : null;
}

function normalizeValidationInput(value: string): string {
  return value.trim().toLocaleLowerCase();
}

export function validateDataValidationInput(
  rule: DataValidationRule | null,
  input: string,
): DataValidationCheckResult {
  if (!rule) return { valid: true, rule: null };

  const normalizedInput = normalizeValidationInput(input);
  const valid = normalizedInput === ""
    ? rule.allowBlank
    : rule.condition.values.some((value) => (
        normalizeValidationInput(value) === normalizedInput
      ));
  if (valid) return { valid: true, rule: cloneDataValidationRule(rule) };

  return {
    valid: false,
    rule: cloneDataValidationRule(rule),
    behavior: rule.invalidBehavior,
    ...(rule.errorMessage ? { message: cloneMessage(rule.errorMessage) } : {}),
  };
}

export function transformDataValidationRanges(
  rules: readonly DataValidationRule[] | undefined,
  transform: (bounds: RectBounds) => RectBounds | null,
): DataValidationRule[] | undefined {
  if (!rules || rules.length === 0) return undefined;
  const transformed = rules.flatMap((rule) => {
    const ranges = rule.ranges.flatMap((range) => {
      const next = transform(normalizeBounds(range));
      return next
        ? [{ start: { ...next.topLeft }, end: { ...next.bottomRight } }]
        : [];
    });
    return ranges.length > 0
      ? [{ ...cloneDataValidationRule(rule), ranges }]
      : [];
  });
  return transformed.length > 0 ? transformed : undefined;
}
