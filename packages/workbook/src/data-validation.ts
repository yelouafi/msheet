import { doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import { isError } from "@msheet/core/errors";
import type {
  CellCoord,
  CellData,
  DataValidationBrokenRangeSourceCode,
  DataValidationComparisonOperator,
  DataValidationMessage,
  DataValidationCondition,
  DataValidationOperand,
  DataValidationListSource,
  DataValidationNumericMode,
  DataValidationPresentation,
  DataValidationRule,
  CellValue,
  NamedRange,
  SelectionRange,
} from "@msheet/core/types";
import { formatCellDisplayValue } from "@msheet/formula/display-format";
import { translateFormulaReferences } from "@msheet/formula-language";
import {
  isNumericValue,
  numericToCanonicalString,
  numericToApproxNumber,
  parseNumericInputWithSeparators,
} from "@msheet/core/numeric";

export interface DataValidationRuleInput {
  id?: string;
  ranges: readonly SelectionRange[];
  condition:
    | ({ kind: "list"; source?: DataValidationListSource; /** Legacy literal-list input accepted for native workbook compatibility. */ values?: readonly string[] })
    | { kind: "boolean" }
    | {
        kind: "number";
        mode: DataValidationNumericMode;
        operator: DataValidationComparisonOperator;
        /** Legacy numbers are accepted while loading pre-operand documents. */
        operand: DataValidationOperand | number;
        operand2?: DataValidationOperand | number;
        formulaAnchor?: CellCoord;
      }
    | { kind: "customFormula"; formula: string; formulaAnchor?: CellCoord };
  presentation?: DataValidationPresentation;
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
  sourceError?: DataValidationSourceError;
}

export interface DataValidationInputContext {
  candidate?: CellData;
  resolveNumericOperand?: (operand: DataValidationOperand) => number | null;
  resolveCustomFormula?: () => boolean;
  locale?: string;
  decimalSeparator?: string;
  thousandsSeparator?: string;
}

export type DataValidationSourceErrorCode =
  | "missingSheet"
  | "missingNamedRange"
  | "invalidRange"
  | DataValidationBrokenRangeSourceCode
  | "empty"
  | "unresolved";

export interface DataValidationSourceError {
  code: DataValidationSourceErrorCode;
  message: string;
}

export interface DataValidationSourceResolution {
  values: string[];
  error?: DataValidationSourceError;
}

export interface DataValidationSourceResolver {
  hasSheet(sheetId: string): boolean;
  getCellData(sheetId: string, row: number, col: number): CellData | undefined;
  getNamedRange(name: string): NamedRange | undefined;
  locale?: string;
  dateOrderPreference?: "browser" | "mdy" | "dmy" | "ymd";
  decimalSeparator?: string;
  thousandsSeparator?: string;
  functionLanguage?: string;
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

function isFormulaOperand(operand: DataValidationOperand): boolean {
  return operand.kind === "formula";
}

function cloneOperand(operand: DataValidationOperand): DataValidationOperand {
  return operand.kind === "formula"
    ? { kind: "formula", formula: operand.formula }
    : { kind: "literal", value: operand.value };
}

function translateOperand(
  operand: DataValidationOperand,
  rowOffset: number,
  colOffset: number,
): DataValidationOperand {
  return operand.kind === "formula"
    ? {
        kind: "formula",
        formula: translateFormulaReferences(operand.formula, rowOffset, colOffset),
      }
    : operand;
}

function findNearestSurvivingAnchor(
  rule: DataValidationRule,
  anchor: CellCoord,
  transform: (bounds: RectBounds) => RectBounds | null,
): { source: CellCoord; target: RectBounds } | null {
  const candidates = rule.ranges.flatMap((range) => {
    const bounds = normalizeBounds(range);
    return [
      { row: bounds.topLeft.row, col: anchor.col },
      { row: bounds.bottomRight.row, col: anchor.col },
      { row: anchor.row, col: bounds.topLeft.col },
      { row: anchor.row, col: bounds.bottomRight.col },
    ];
  });

  let nearest: { source: CellCoord; target: RectBounds; distance: number } | null = null;
  for (const candidate of candidates) {
    const rowDistance = candidate.row - anchor.row;
    const colDistance = candidate.col - anchor.col;
    if (rowDistance !== 0 && colDistance !== 0) continue;
    const distance = Math.abs(rowDistance) + Math.abs(colDistance);
    if (distance === 0) continue;
    const rowStep = Math.sign(rowDistance);
    const colStep = Math.sign(colDistance);
    const candidateTarget = transform({ topLeft: candidate, bottomRight: candidate });
    if (!candidateTarget) continue;

    let low = 1;
    let high = distance;
    while (low < high) {
      const mid = Math.floor((low + high) / 2);
      const point = {
        row: anchor.row + rowStep * mid,
        col: anchor.col + colStep * mid,
      };
      if (transform({ topLeft: point, bottomRight: point })) {
        high = mid;
      } else {
        low = mid + 1;
      }
    }
    const source = {
      row: anchor.row + rowStep * low,
      col: anchor.col + colStep * low,
    };
    const target = transform({ topLeft: source, bottomRight: source });
    if (!target || (nearest && low >= nearest.distance)) continue;
    nearest = { source, target, distance: low };
  }
  return nearest;
}

const MAX_DATA_VALIDATION_DATE_SERIAL = 2_958_465;
const SECONDS_PER_DAY = 86_400;

export function isValidDataValidationLiteralOperandValue(
  value: number,
  mode: DataValidationNumericMode,
): boolean {
  if (!Number.isFinite(value)) return false;
  if (mode === "textLength") {
    return Number.isSafeInteger(value) && value >= 0;
  }
  if (mode === "date") {
    return Number.isInteger(value)
      && value >= 0
      && value <= MAX_DATA_VALIDATION_DATE_SERIAL;
  }
  if (mode === "time") {
    if (value < 0 || value >= 1) return false;
    const canonicalValue = Math.round(value * SECONDS_PER_DAY) / SECONDS_PER_DAY;
    return value === canonicalValue;
  }
  return true;
}

function normalizeOperand(
  operand: DataValidationOperand | number,
  mode: DataValidationNumericMode,
): DataValidationOperand | null {
  if (typeof operand === "number") {
    return isValidDataValidationLiteralOperandValue(operand, mode)
      ? { kind: "literal", value: operand }
      : null;
  }
  if (!operand || typeof operand !== "object") return null;
  if (operand.kind === "literal") {
    return isValidDataValidationLiteralOperandValue(operand.value, mode)
      ? { kind: "literal", value: operand.value }
      : null;
  }
  if (operand.kind === "formula") {
    const formula = operand.formula.trim();
    return formula.startsWith("=") && formula.length > 1
      ? { kind: "formula", formula }
      : null;
  }
  return null;
}

export function cloneDataValidationRule(rule: DataValidationRule): DataValidationRule {
  const condition: DataValidationCondition = rule.condition.kind === "boolean"
    ? { kind: "boolean" }
    : rule.condition.kind === "number"
      ? {
          kind: "number",
          mode: rule.condition.mode,
          operator: rule.condition.operator,
          operand: cloneOperand(rule.condition.operand),
          ...(rule.condition.operand2 !== undefined
            ? { operand2: cloneOperand(rule.condition.operand2) }
            : {}),
          ...(rule.condition.formulaAnchor
            ? { formulaAnchor: { ...rule.condition.formulaAnchor } }
            : {}),
        }
      : rule.condition.kind === "customFormula"
        ? {
            kind: "customFormula",
            formula: rule.condition.formula,
            formulaAnchor: { ...rule.condition.formulaAnchor },
          }
      : (() => {
        const source = rule.condition.source;
        const clonedSource: DataValidationListSource = source.kind === "literal"
          ? { kind: "literal", values: [...source.values] }
          : source.kind === "range"
            ? {
                kind: "range",
                sheetId: source.sheetId,
                range: cloneRange(source.range),
                ...(source.broken ? { broken: { ...source.broken } } : {}),
              }
            : { kind: "namedRange", name: source.name };
        return {
          kind: "list",
          source: clonedSource,
          ...(source.kind === "literal" ? { values: [...source.values] } : {}),
        };
      })();
  return {
    id: rule.id,
    ranges: rule.ranges.map(cloneRange),
    condition,
    ...(rule.presentation ? { presentation: { ...rule.presentation } } : {}),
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

function cloneSource(source: DataValidationListSource): DataValidationListSource {
  return source.kind === "literal"
    ? { kind: "literal", values: [...source.values] }
    : source.kind === "range"
      ? {
          kind: "range",
          sheetId: source.sheetId.trim(),
          range: cloneRange(source.range),
          ...(source.broken ? { broken: { ...source.broken } } : {}),
        }
      : { kind: "namedRange", name: source.name.trim() };
}

function normalizeSource(
  condition: DataValidationRuleInput["condition"],
): DataValidationListSource | null {
  if (condition.kind !== "list") return null;
  if (condition.source) {
    const source = cloneSource(condition.source);
    if (source.kind === "literal") {
      source.values = normalizeValues(source.values);
    }
    return source;
  }
  if (condition.values) {
    return { kind: "literal", values: normalizeValues(condition.values) };
  }
  return null;
}

export function normalizeDataValidationRule(
  input: DataValidationRuleInput,
  fallbackId = "dv-1",
): DataValidationRule | null {
  const ranges = normalizeRanges(input.ranges);
  if (ranges.length === 0) return null;
  if (input.condition.kind === "boolean") {
    return {
      id: input.id?.trim() || fallbackId,
      ranges,
      condition: { kind: "boolean" },
      ...(input.presentation ? { presentation: { ...input.presentation } } : {}),
      invalidBehavior: input.invalidBehavior ?? "reject",
      allowBlank: input.allowBlank ?? true,
      ...(input.inputMessage ? { inputMessage: cloneMessage(input.inputMessage) } : {}),
      ...(input.errorMessage ? { errorMessage: cloneMessage(input.errorMessage) } : {}),
    };
  }

  if (input.condition.kind === "number") {
    const { mode, operator } = input.condition;
    const operand = normalizeOperand(input.condition.operand, mode);
    const operand2 = input.condition.operand2 === undefined
      ? null
      : normalizeOperand(input.condition.operand2, mode);
    const isBetween = operator === "between" || operator === "notBetween";
    if (
      (mode !== "wholeNumber"
        && mode !== "decimal"
        && mode !== "date"
        && mode !== "time"
        && mode !== "textLength")
      || !isDataValidationComparisonOperator(operator)
      || !operand
      || (isBetween && !operand2)
    ) {
      return null;
    }
    return {
      id: input.id?.trim() || fallbackId,
      ranges,
      condition: {
        kind: "number",
        mode,
        operator,
        operand,
        ...(isBetween ? { operand2: operand2! } : {}),
        ...(isFormulaOperand(operand) || (operand2 && isFormulaOperand(operand2))
          ? {
              formulaAnchor: input.condition.formulaAnchor && isValidCoord(input.condition.formulaAnchor)
                ? { ...input.condition.formulaAnchor }
                : { ...normalizeBounds(ranges[0]!).topLeft },
            }
          : {}),
      },
      invalidBehavior: input.invalidBehavior ?? "reject",
      allowBlank: input.allowBlank ?? true,
      ...(input.inputMessage ? { inputMessage: cloneMessage(input.inputMessage) } : {}),
      ...(input.errorMessage ? { errorMessage: cloneMessage(input.errorMessage) } : {}),
    };
  }

  if (input.condition.kind === "customFormula") {
    const formula = input.condition.formula.trim();
    if (!formula.startsWith("=") || formula.length <= 1) return null;
    return {
      id: input.id?.trim() || fallbackId,
      ranges,
      condition: {
        kind: "customFormula",
        formula,
        formulaAnchor: input.condition.formulaAnchor && isValidCoord(input.condition.formulaAnchor)
          ? { ...input.condition.formulaAnchor }
          : { ...normalizeBounds(ranges[0]!).topLeft },
      },
      invalidBehavior: input.invalidBehavior ?? "reject",
      allowBlank: input.allowBlank ?? true,
      ...(input.inputMessage ? { inputMessage: cloneMessage(input.inputMessage) } : {}),
      ...(input.errorMessage ? { errorMessage: cloneMessage(input.errorMessage) } : {}),
    };
  }

  const source = normalizeSource(input.condition);
  if (!source || (source.kind === "literal" && source.values.length === 0)) return null;

  return {
    id: input.id?.trim() || fallbackId,
    ranges,
    condition: {
      kind: "list",
      source,
      ...(source.kind === "literal" ? { values: [...source.values] } : {}),
    },
    ...(input.presentation ? { presentation: { ...input.presentation } } : {}),
    invalidBehavior: input.invalidBehavior ?? "reject",
    allowBlank: input.allowBlank ?? true,
    ...(input.inputMessage ? { inputMessage: cloneMessage(input.inputMessage) } : {}),
    ...(input.errorMessage ? { errorMessage: cloneMessage(input.errorMessage) } : {}),
  };
}

function isDataValidationComparisonOperator(
  value: string,
): value is DataValidationComparisonOperator {
  return value === "equal"
    || value === "notEqual"
    || value === "greaterThan"
    || value === "lessThan"
    || value === "greaterThanOrEqual"
    || value === "lessThanOrEqual"
    || value === "between"
    || value === "notBetween";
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

function isValidSourceCoord(coord: CellCoord): boolean {
  return isValidCoord(coord);
}

function normalizeSourceValues(values: readonly string[]): string[] {
  return normalizeValues(values);
}

function resolveRangeValues(
  sheetId: string,
  range: SelectionRange,
  resolver: DataValidationSourceResolver,
  brokenCode?: DataValidationBrokenRangeSourceCode,
): DataValidationSourceResolution {
  if (brokenCode === "deletedRange") {
    return {
      values: [],
      error: {
        code: "deletedRange",
        message: "The validation source range was deleted. Choose another range.",
      },
    };
  }
  if (!resolver.hasSheet(sheetId)) {
    return {
      values: [],
      error: {
        code: "missingSheet",
        message: "The validation source sheet no longer exists. Choose another range.",
      },
    };
  }
  if (!isValidSourceCoord(range.start) || !isValidSourceCoord(range.end)) {
    return {
      values: [],
      error: {
        code: "invalidRange",
        message: "The validation source range is invalid. Choose a valid range.",
      },
    };
  }

  const startRow = Math.min(range.start.row, range.end.row);
  const endRow = Math.max(range.start.row, range.end.row);
  const startCol = Math.min(range.start.col, range.end.col);
  const endCol = Math.max(range.start.col, range.end.col);
  const rawValues: string[] = [];
  for (let row = startRow; row <= endRow; row += 1) {
    for (let col = startCol; col <= endCol; col += 1) {
      const cell = resolver.getCellData(sheetId, row, col);
      const value = formatCellDisplayValue(
        cell,
        resolver.locale,
        resolver.dateOrderPreference,
        resolver.decimalSeparator,
        resolver.thousandsSeparator,
        resolver.functionLanguage,
      );
      rawValues.push(value);
    }
  }
  const values = normalizeSourceValues(rawValues);
  return values.length > 0
    ? { values }
    : {
        values: [],
        error: {
          code: "empty",
          message: "The validation source is empty. Add a nonblank source cell.",
        },
      };
}

export function resolveDataValidationSource(
  source: DataValidationListSource,
  resolver: DataValidationSourceResolver,
): DataValidationSourceResolution {
  switch (source.kind) {
    case "literal": {
      const values = normalizeSourceValues(source.values);
      return values.length > 0
        ? { values }
        : {
            values: [],
            error: {
              code: "empty",
              message: "The validation list is empty. Add a nonblank value.",
            },
          };
    }
    case "range":
      return resolveRangeValues(source.sheetId, source.range, resolver, source.broken?.code);
    case "namedRange": {
      const namedRange = resolver.getNamedRange(source.name);
      if (!namedRange) {
        return {
          values: [],
          error: {
            code: "missingNamedRange",
            message: `The named range “${source.name || "(blank)"}” no longer exists. Choose another named range.`,
          },
        };
      }
      return resolveRangeValues(
        namedRange.sheetId,
        { start: namedRange.start, end: namedRange.end },
        resolver,
        namedRange.referenceError ? "deletedRange" : undefined,
      );
    }
  }
}

export function validateDataValidationInput(
  rule: DataValidationRule | null,
  input: string,
  resolution?: DataValidationSourceResolution,
  context: DataValidationInputContext = {},
): DataValidationCheckResult {
  if (!rule) return { valid: true, rule: null };

  if (rule.condition.kind === "boolean") {
    const normalizedInput = normalizeValidationInput(input);
    const valid = input === ""
      ? rule.allowBlank
      : normalizedInput === "true" || normalizedInput === "false";
    if (valid) return { valid: true, rule: cloneDataValidationRule(rule) };
    return {
      valid: false,
      rule: cloneDataValidationRule(rule),
      behavior: rule.invalidBehavior,
      ...(rule.errorMessage ? { message: cloneMessage(rule.errorMessage) } : {}),
    };
  }

  if (rule.condition.kind === "number") {
    const numericInput = rule.condition.mode === "textLength"
      ? resolveTextLengthValidationInput(input, context)
      : resolveNumericValidationInput(input, rule.condition.mode, context);
    const valid = numericInput.kind === "blank"
      ? rule.allowBlank
      : numericInput.kind === "number"
        && (rule.condition.mode !== "wholeNumber" || Number.isInteger(numericInput.value))
        && compareDataValidationNumber(numericInput.value, rule.condition, context);
    if (valid) return { valid: true, rule: cloneDataValidationRule(rule) };
    return {
      valid: false,
      rule: cloneDataValidationRule(rule),
      behavior: rule.invalidBehavior,
      ...(rule.errorMessage ? { message: cloneMessage(rule.errorMessage) } : {}),
    };
  }

  if (rule.condition.kind === "customFormula") {
    const finalInput = context.candidate?.input ?? input;
    const valid = finalInput === "" && rule.allowBlank
      ? true
      : context.resolveCustomFormula?.() ?? true;
    if (valid) return { valid: true, rule: cloneDataValidationRule(rule) };
    return {
      valid: false,
      rule: cloneDataValidationRule(rule),
      behavior: rule.invalidBehavior,
      ...(rule.errorMessage ? { message: cloneMessage(rule.errorMessage) } : {}),
    };
  }

  const source = rule.condition.source;
  const resolved = resolution ?? (
    source.kind === "literal"
      ? resolveDataValidationSource(source, {
          hasSheet: () => true,
          getCellData: () => undefined,
          getNamedRange: () => undefined,
        })
      : {
          values: [],
          error: {
            code: "unresolved" as const,
            message: "The validation source could not be resolved.",
          },
        }
  );
  const normalizedInput = normalizeValidationInput(input);
  const valid = input === ""
    ? rule.allowBlank
    : !resolved.error && resolved.values.some((value) => (
        normalizeValidationInput(value) === normalizedInput
      ));
  if (valid) {
    return {
      valid: true,
      rule: cloneDataValidationRule(rule),
      ...(resolved.error ? { sourceError: resolved.error } : {}),
    };
  }

  return {
    valid: false,
    rule: cloneDataValidationRule(rule),
    behavior: rule.invalidBehavior,
    ...(rule.errorMessage ? { message: cloneMessage(rule.errorMessage) } : {}),
    ...(resolved.error ? { sourceError: resolved.error } : {}),
  };
}

type ResolvedNumericValidationInput =
  | { kind: "blank" }
  | { kind: "invalid" }
  | { kind: "number"; value: number };

function resolveNumericValidationInput(
  input: string,
  mode: DataValidationNumericMode,
  context: DataValidationInputContext,
): ResolvedNumericValidationInput {
  if (input === "") return { kind: "blank" };

  const candidate = context.candidate;
  if (candidate) {
    if (candidate.input === "" || (
      candidate.source?.kind === "formula"
      && (candidate.value === null || candidate.value === "")
    )) {
      return { kind: "blank" };
    }
    const acceptsTemporal = mode === "date" || mode === "time";
    if (
      candidate.source?.kind !== "number"
      && candidate.source?.kind !== "formula"
      && !(acceptsTemporal && candidate.source?.kind === "temporal")
    ) {
      return { kind: "invalid" };
    }
    const value = typeof candidate.value === "number"
      ? candidate.value
      : isNumericValue(candidate.value)
        ? numericToApproxNumber(candidate.value)
        : null;
    return value !== null && Number.isFinite(value)
      ? { kind: "number", value }
      : { kind: "invalid" };
  }

  const parsed = parseNumericInputWithSeparators(input, {
    locale: context.locale,
    decimalSeparator: context.decimalSeparator,
    thousandsSeparator: context.thousandsSeparator,
  });
  if (parsed === null) return { kind: "invalid" };
  const value = numericToApproxNumber(parsed);
  return Number.isFinite(value)
    ? { kind: "number", value }
    : { kind: "invalid" };
}

function resolveTextLengthValidationInput(
  input: string,
  context: DataValidationInputContext,
): ResolvedNumericValidationInput {
  if (input === "") return { kind: "blank" };

  const candidate = context.candidate;
  if (!candidate) return { kind: "number", value: Array.from(input).length };
  if (candidate.input === "") return { kind: "blank" };
  const text = getDataValidationTextValue(candidate.value);
  return text === null
    ? { kind: "invalid" }
    : { kind: "number", value: Array.from(text).length };
}

function getDataValidationTextValue(value: CellValue): string | null {
  if (value === null || isError(value)) return null;
  if (typeof value === "string") return value;
  if (typeof value === "boolean") return value ? "TRUE" : "FALSE";
  if (isNumericValue(value)) return numericToCanonicalString(value);
  return null;
}

function compareDataValidationNumber(
  value: number,
  condition: Extract<DataValidationCondition, { kind: "number" }>,
  context: DataValidationInputContext,
): boolean {
  const operand = resolveNumericOperand(condition.operand, context);
  const operand2 = condition.operand2
    ? resolveNumericOperand(condition.operand2, context)
    : null;
  if (operand === null || (
    (condition.operator === "between" || condition.operator === "notBetween")
    && operand2 === null
  ) || (
    condition.mode === "textLength"
    && (
      !isValidDataValidationLiteralOperandValue(operand, condition.mode)
      || (operand2 !== null && !isValidDataValidationLiteralOperandValue(operand2, condition.mode))
    )
  )) return false;

  switch (condition.operator) {
    case "equal":
      return value === operand;
    case "notEqual":
      return value !== operand;
    case "greaterThan":
      return value > operand;
    case "lessThan":
      return value < operand;
    case "greaterThanOrEqual":
      return value >= operand;
    case "lessThanOrEqual":
      return value <= operand;
    case "between": {
      const lower = Math.min(operand, operand2!);
      const upper = Math.max(operand, operand2!);
      return value >= lower && value <= upper;
    }
    case "notBetween": {
      const lower = Math.min(operand, operand2!);
      const upper = Math.max(operand, operand2!);
      return value < lower || value > upper;
    }
  }
}

function resolveNumericOperand(
  operand: DataValidationOperand,
  context: DataValidationInputContext,
): number | null {
  if (operand.kind === "literal") return operand.value;
  return context.resolveNumericOperand?.(operand) ?? null;
}

export function transformDataValidationSourceRanges(
  rules: readonly DataValidationRule[] | undefined,
  transform: (source: Extract<DataValidationListSource, { kind: "range" }>) => RectBounds | null,
): DataValidationRule[] | undefined {
  if (!rules || rules.length === 0) return undefined;
  return rules.map((rule) => {
    if (rule.condition.kind !== "list") return cloneDataValidationRule(rule);
    const source = rule.condition.source;
    if (source.kind !== "range") return cloneDataValidationRule(rule);
    if (source.broken) return cloneDataValidationRule(rule);
    const next = transform(source);
    return {
      ...cloneDataValidationRule(rule),
      condition: {
        kind: "list",
        source: {
          kind: "range",
          sheetId: source.sheetId,
          range: next
            ? { start: { ...next.topLeft }, end: { ...next.bottomRight } }
            : cloneRange(source.range),
          ...(next ? {} : { broken: { code: "deletedRange" as const } }),
        },
      },
    };
  });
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
    if (ranges.length === 0) return [];
    const cloned = cloneDataValidationRule(rule);
    if (
      (cloned.condition.kind === "number" || cloned.condition.kind === "customFormula")
      && cloned.condition.formulaAnchor
    ) {
      const anchor = cloned.condition.formulaAnchor;
      const nextAnchor = transform({ topLeft: anchor, bottomRight: anchor });
      if (nextAnchor) {
        cloned.condition.formulaAnchor = { ...nextAnchor.topLeft };
      } else {
        const survivingAnchor = findNearestSurvivingAnchor(rule, anchor, transform);
        if (survivingAnchor) {
          const rowOffset = survivingAnchor.source.row - anchor.row;
          const colOffset = survivingAnchor.source.col - anchor.col;
          if (cloned.condition.kind === "number") {
            cloned.condition.operand = translateOperand(
              cloned.condition.operand,
              rowOffset,
              colOffset,
            );
            if (cloned.condition.operand2) {
              cloned.condition.operand2 = translateOperand(
                cloned.condition.operand2,
                rowOffset,
                colOffset,
              );
            }
          } else {
            cloned.condition.formula = translateFormulaReferences(
              cloned.condition.formula,
              rowOffset,
              colOffset,
            );
          }
          cloned.condition.formulaAnchor = { ...survivingAnchor.target.topLeft };
        } else {
          cloned.condition.formulaAnchor = { ...normalizeBounds(ranges[0]!).topLeft };
        }
      }
    }
    return [{ ...cloned, ranges }];
  });
  return transformed.length > 0 ? transformed : undefined;
}
