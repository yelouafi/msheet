import {parse} from "@msheet/formula/parser";
import {tokenize} from "@msheet/formula/tokenizer";
import {isCellCoordinate} from "@msheet/core/cell-address";
import { doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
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
  NamedRange,
  SelectionRange,
} from "@msheet/core/types";

export interface DataValidationRuleInput {
  id?: string;
  ranges: readonly SelectionRange[];
  condition:
    | ({ kind: "list"; source: DataValidationListSource; formulaAnchor?: CellCoord })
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

type UnionKeys<Union> = Union extends unknown ? keyof Union : never;
type UnionFieldValue<Union, Field extends PropertyKey> = Union extends unknown
  ? Field extends keyof Union ? Union[Field] : never
  : never;
type DataValidationFieldPolicies<Source extends object> = {
  [Field in UnionKeys<Source>]-?: {
    clone: (source: Source) => UnionFieldValue<Source, Field> | undefined;
  };
};

function cloneDataValidationFields<Source extends object>(
  source: Source,
  policies: object,
): Source {
  const result: Record<string, unknown> = {};
  const runtimePolicies = policies as Record<string, {
    clone: (candidate: Source) => unknown;
  }>;
  for (const [field, policy] of Object.entries(runtimePolicies)) {
    const value = policy.clone(source);
    if (value !== undefined) result[field] = value;
  }
  return result as Source;
}

type DataValidationOperandFieldPolicies = {
  [Kind in DataValidationOperand["kind"]]: DataValidationFieldPolicies<
    Extract<DataValidationOperand, { kind: Kind }>
  >;
};

const DATA_VALIDATION_OPERAND_FIELD_POLICIES = {
  literal: {
    kind: { clone: () => "literal" as const },
    value: { clone: (operand) => operand.value },
  },
  formula: {
    kind: { clone: () => "formula" as const },
    formula: {
      clone: (operand) => operand.formula,
    },
  },
} satisfies DataValidationOperandFieldPolicies;

function cloneOperand(operand: DataValidationOperand): DataValidationOperand {
  return cloneDataValidationFields(
    operand,
    DATA_VALIDATION_OPERAND_FIELD_POLICIES[operand.kind],
  );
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

type DataValidationListSourceFieldPolicies = {
  [Kind in DataValidationListSource["kind"]]: DataValidationFieldPolicies<
    Extract<DataValidationListSource, { kind: Kind }>
  >;
};

const DATA_VALIDATION_LIST_SOURCE_FIELD_POLICIES = {
  literal: {
    kind: { clone: () => "literal" as const },
    values: {
      clone: (source) => [...source.values],
    },
  },
  reference: {
    kind: { clone: () => "reference" as const },
    formula: { clone: (source) => source.formula },
  },
  namedRange: {
    kind: { clone: () => "namedRange" as const },
    name: { clone: (source) => source.name },
  },
} satisfies DataValidationListSourceFieldPolicies;

function cloneDataValidationListSource(
  source: DataValidationListSource,
): DataValidationListSource {
  return cloneDataValidationFields(
    source,
    DATA_VALIDATION_LIST_SOURCE_FIELD_POLICIES[source.kind],
  );
}

type DataValidationConditionFieldPolicies = {
  [Kind in DataValidationCondition["kind"]]: DataValidationFieldPolicies<
    Extract<DataValidationCondition, { kind: Kind }>
  >;
};

/** Runtime clone policy, exhaustive over every field of every condition variant. */
const DATA_VALIDATION_CONDITION_FIELD_POLICIES = {
  boolean: {
    kind: { clone: () => "boolean" as const },
  },
  list: {
    formulaAnchor: {clone: condition => condition.formulaAnchor ? {...condition.formulaAnchor} : undefined},
    kind: { clone: () => "list" as const },
    source: {
      clone: (condition) => cloneDataValidationListSource(condition.source),
    },
    values: {
      clone: (condition) => condition.source.kind === "literal"
        ? [...condition.source.values]
        : condition.values ? [...condition.values] : undefined,
    },
  },
  number: {
    kind: { clone: () => "number" as const },
    mode: { clone: (condition) => condition.mode },
    operator: {
      clone: (condition) => condition.operator,
    },
    operand: {
      clone: (condition) => cloneOperand(condition.operand),
    },
    operand2: {
      clone: (condition) => condition.operand2
        ? cloneOperand(condition.operand2)
        : undefined,
    },
    formulaAnchor: {
      clone: (condition) => condition.formulaAnchor
        ? { ...condition.formulaAnchor }
        : undefined,
    },
  },
  customFormula: {
    kind: { clone: () => "customFormula" as const },
    formula: {
      clone: (condition) => condition.formula,
    },
    formulaAnchor: {
      clone: (condition) => ({ ...condition.formulaAnchor }),
    },
  },
} satisfies DataValidationConditionFieldPolicies;

function cloneDataValidationCondition(
  condition: DataValidationCondition,
): DataValidationCondition {
  return cloneDataValidationFields(
    condition,
    DATA_VALIDATION_CONDITION_FIELD_POLICIES[condition.kind],
  );
}

type DataValidationRuleFieldCloners = {
  [Field in keyof DataValidationRule]-?: {
    clone: (value: DataValidationRule[Field]) => DataValidationRule[Field];
  };
};

/** Runtime clone implementation, exhaustive over every durable rule field. */
const DATA_VALIDATION_RULE_FIELD_CLONERS = {
  id: { clone: (value) => value },
  ranges: { clone: (value) => value.map(cloneRange) },
  condition: { clone: (value) => cloneDataValidationCondition(value) },
  presentation: { clone: (value) => value ? { ...value } : undefined },
  invalidBehavior: { clone: (value) => value },
  allowBlank: { clone: (value) => value },
  inputMessage: { clone: (value) => cloneMessage(value) },
  errorMessage: { clone: (value) => cloneMessage(value) },
} satisfies DataValidationRuleFieldCloners;

type DataValidationRuleField = keyof typeof DATA_VALIDATION_RULE_FIELD_CLONERS;

const DATA_VALIDATION_RULE_FIELDS = Object.keys(
  DATA_VALIDATION_RULE_FIELD_CLONERS,
) as DataValidationRuleField[];

function cloneDataValidationRuleField<Field extends DataValidationRuleField>(
  field: Field,
  value: DataValidationRule[Field],
): DataValidationRule[Field] {
  const descriptor = DATA_VALIDATION_RULE_FIELD_CLONERS[field] as unknown as {
    clone: (candidate: DataValidationRule[Field]) => DataValidationRule[Field];
  };
  return descriptor.clone(value);
}

export function cloneDataValidationRule(rule: DataValidationRule): DataValidationRule {
  const result: Partial<DataValidationRule> = {};
  const mutableResult = result as Record<DataValidationRuleField, unknown>;
  for (const field of DATA_VALIDATION_RULE_FIELDS) {
    const value = rule[field];
    if (value !== undefined) {
      mutableResult[field] = cloneDataValidationRuleField(field, value);
    }
  }
  return result as DataValidationRule;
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
    : source.kind === "reference"
      ? {kind: "reference", formula: source.formula.trim()}
      : { kind: "namedRange", name: source.name.trim() };
}

function normalizeSource(
  condition: DataValidationRuleInput["condition"],
): DataValidationListSource | null {
  if (condition.kind !== "list") return null;
  if (condition.source) {
    if (condition.source.kind === "reference" && !isValidDataValidationReferenceFormula(condition.source.formula)) return null;
    const source = cloneSource(condition.source);
    if (source.kind === "literal") {
      source.values = normalizeValues(source.values);
    }
    return source;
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
      ...(source.kind === "reference" ? {formulaAnchor: input.condition.formulaAnchor && isValidCoord(input.condition.formulaAnchor)
        ? {...input.condition.formulaAnchor} : {...normalizeBounds(ranges[0]).topLeft}} : {}),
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

/** The list-source grammar admits one worksheet area, including durable broken references. */
export function isValidDataValidationReferenceFormula(formula: string): boolean {
  if (typeof formula !== "string" || !formula.startsWith("=")) return false;
  const sheet = "(?:'(?:[^'\\[\\]:]|'')+'|[\\p{L}\\p{N}_][\\p{L}\\p{N}_.]*)!";
  const cell = "\\$?[A-Za-z]{1,3}\\$?[1-9][0-9]*";
  const area = `(?:${cell}(?::${cell})?|\\$?[A-Za-z]{1,3}:\\$?[A-Za-z]{1,3}|\\$?[1-9][0-9]*:\\$?[1-9][0-9]*|#REF!)`;
  if (!new RegExp(`^=(?:${sheet})?${area}$`, "u").test(formula)) return false;
  if (formula.endsWith("#REF!")) return true;
  try {
    const ast = parse(tokenize(formula.slice(1), {decimalSeparator: "."}));
    const refs = ast.type === "cellRef" ? [ast.ref] : ast.type === "range" ? [ast.start, ast.end] : undefined;
    return !!refs && refs.every(ref => isCellCoordinate(ref.row, ref.col));
  } catch {return false;}
}
