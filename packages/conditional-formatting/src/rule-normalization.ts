import { normalizeBounds } from "@msheet/core/bounds";
import {
  normalizeConcreteCellFormat,
} from "@msheet/core/cell-format";
import { normalizeDocumentColor } from "@msheet/core/document-colors";
import type { DeepReadonly } from "@msheet/core/readonly";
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
  {fingerprint: string; rules: ConditionalFormatRule[]}
>();
const preparedRuleSets = new WeakSet<ConditionalFormatRule[]>();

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

type UnionKeys<Union> = Union extends unknown ? keyof Union : never;

type UnionFieldValue<Union, Field extends PropertyKey> = Union extends unknown
  ? Field extends keyof Union ? Union[Field] : never
  : never;

type FieldProjectors<Source extends object> = {
  [Field in UnionKeys<Source>]-?: (
    source: Source,
  ) => UnionFieldValue<Source, Field> | undefined;
};

function projectObjectFields<Source extends object>(
  source: Source,
  projectors: object,
): Source {
  const result: Record<string, unknown> = {};
  const runtimeProjectors = projectors as Record<
    string,
    (candidate: Source) => unknown
  >;
  for (const [field, project] of Object.entries(runtimeProjectors)) {
    const value = project(source);
    if (value !== undefined) result[field] = value;
  }
  return result as Source;
}

const CONDITIONAL_FORMAT_FORMULA_OPERAND_FIELD_CLONERS = {
  kind: () => "formula" as const,
  formula: (operand) => operand.formula,
} satisfies FieldProjectors<ConditionalFormatFormulaOperand>;

function cloneFormulaOperand(
  operand: ConditionalFormatFormulaOperand,
): ConditionalFormatFormulaOperand {
  return projectObjectFields(
    operand,
    CONDITIONAL_FORMAT_FORMULA_OPERAND_FIELD_CLONERS,
  );
}

function cloneNumberOperand(
  operand: ConditionalFormatNumberOperand,
): ConditionalFormatNumberOperand {
  return isFormulaOperand(operand) ? cloneFormulaOperand(operand) : operand;
}

function cloneTextOperand(
  operand: ConditionalFormatTextOperand,
): ConditionalFormatTextOperand {
  return isFormulaOperand(operand) ? cloneFormulaOperand(operand) : operand;
}

function normalizeFormulaOperand(
  operand: ConditionalFormatFormulaOperand,
  options: ConditionalFormatNormalizationOptions = {},
): ConditionalFormatFormulaOperand | null {
  const formula = normalizeConditionalFormatFormulaInput(operand.formula, options);
  return formula ? { kind: "formula", formula } : null;
}

type ConditionalFormatColorScaleStopFieldCloners = {
  [Type in ConditionalFormatColorScaleStop["type"]]: FieldProjectors<
    Extract<ConditionalFormatColorScaleStop, { type: Type }>
  >;
};

const CONDITIONAL_FORMAT_COLOR_SCALE_STOP_FIELD_CLONERS = {
  min: { type: () => "min" as const },
  mid: { type: () => "mid" as const },
  max: { type: () => "max" as const },
  number: {
    type: () => "number" as const,
    value: (stop) => stop.value,
  },
  percent: {
    type: () => "percent" as const,
    value: (stop) => stop.value,
  },
  percentile: {
    type: () => "percentile" as const,
    value: (stop) => stop.value,
  },
  formula: {
    type: () => "formula" as const,
    value: (stop) => cloneFormulaOperand(stop.value),
  },
} satisfies ConditionalFormatColorScaleStopFieldCloners;

function cloneColorScaleStop(
  stop: ConditionalFormatColorScaleStop | undefined,
): ConditionalFormatColorScaleStop | undefined {
  if (!stop) return undefined;
  return projectObjectFields(
    stop,
    CONDITIONAL_FORMAT_COLOR_SCALE_STOP_FIELD_CLONERS[stop.type],
  );
}

function cloneDataBarStop(
  stop: ConditionalFormatDataBarStop | undefined,
): ConditionalFormatDataBarStop | undefined {
  return cloneColorScaleStop(stop) as ConditionalFormatDataBarStop | undefined;
}

type ConditionalFormatIconSetThresholdFieldCloners = {
  [Type in ConditionalFormatIconSetThreshold["type"]]: FieldProjectors<
    Extract<ConditionalFormatIconSetThreshold, { type: Type }>
  >;
};

const CONDITIONAL_FORMAT_ICON_SET_THRESHOLD_FIELD_CLONERS = {
  number: {
    type: () => "number" as const,
    value: (threshold) => cloneNumberOperand(threshold.value),
    inclusive: (threshold) => threshold.inclusive === false ? false : undefined,
  },
  percent: {
    type: () => "percent" as const,
    value: (threshold) => cloneNumberOperand(threshold.value),
    inclusive: (threshold) => threshold.inclusive === false ? false : undefined,
  },
  percentile: {
    type: () => "percentile" as const,
    value: (threshold) => cloneNumberOperand(threshold.value),
    inclusive: (threshold) => threshold.inclusive === false ? false : undefined,
  },
  formula: {
    type: () => "formula" as const,
    value: (threshold) => cloneFormulaOperand(threshold.value),
    inclusive: (threshold) => threshold.inclusive === false ? false : undefined,
  },
} satisfies ConditionalFormatIconSetThresholdFieldCloners;

function cloneIconSetThreshold(
  threshold: ConditionalFormatIconSetThreshold,
): ConditionalFormatIconSetThreshold {
  return projectObjectFields(
    threshold,
    CONDITIONAL_FORMAT_ICON_SET_THRESHOLD_FIELD_CLONERS[threshold.type],
  );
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

type ConditionalFormatConditionFieldCloners = {
  [Type in ConditionalFormatCondition["type"]]: FieldProjectors<
    Extract<ConditionalFormatCondition, { type: Type }>
  >;
};

/** Runtime clone policy, exhaustive over every field of every condition variant. */
const CONDITIONAL_FORMAT_CONDITION_FIELD_CLONERS = {
  cellValue: {
    type: () => "cellValue" as const,
    operator: (condition) => condition.operator,
    value: (condition) => cloneNumberOperand(condition.value),
    value2: (condition) => "value2" in condition
      ? cloneNumberOperand(condition.value2)
      : undefined,
  },
  text: {
    type: () => "text" as const,
    operator: (condition) => condition.operator,
    value: (condition) => cloneTextOperand(condition.value),
  },
  blank: {
    type: () => "blank" as const,
    operator: (condition) => condition.operator,
  },
  error: {
    type: () => "error" as const,
    operator: (condition) => condition.operator,
  },
  duplicateValues: {
    type: () => "duplicateValues" as const,
    operator: (condition) => condition.operator,
  },
  colorScale: {
    type: () => "colorScale" as const,
    minColor: (condition) => condition.minColor,
    min: (condition) => cloneColorScaleStop(condition.min),
    midColor: (condition) => condition.midColor || undefined,
    mid: (condition) => cloneColorScaleStop(condition.mid),
    maxColor: (condition) => condition.maxColor,
    max: (condition) => cloneColorScaleStop(condition.max),
  },
  dataBar: {
    type: () => "dataBar" as const,
    color: (condition) => condition.color,
    negativeColor: (condition) => condition.negativeColor || undefined,
    axisColor: (condition) => condition.axisColor || undefined,
    min: (condition) => cloneDataBarStop(condition.min),
    max: (condition) => cloneDataBarStop(condition.max),
    showValue: (condition) => condition.showValue === false ? false : undefined,
  },
  iconSet: {
    type: () => "iconSet" as const,
    iconSet: (condition) => condition.iconSet,
    thresholds: (condition) => [
      cloneIconSetThreshold(condition.thresholds[0]),
      cloneIconSetThreshold(condition.thresholds[1]),
    ],
    reverse: (condition) => condition.reverse ? true : undefined,
    showValue: (condition) => condition.showValue === false ? false : undefined,
  },
  rankedValues: {
    type: () => "rankedValues" as const,
    direction: (condition) => condition.direction,
    mode: (condition) => condition.mode,
    value: (condition) => condition.value,
  },
  averageValues: {
    type: () => "averageValues" as const,
    operator: (condition) => condition.operator,
  },
  formula: {
    type: () => "formula" as const,
    formula: (condition) => condition.formula,
  },
  date: {
    type: () => "date" as const,
    operator: (condition) => condition.operator,
    value: (condition) => "value" in condition
      ? cloneNumberOperand(condition.value)
      : undefined,
  },
} satisfies ConditionalFormatConditionFieldCloners;

function cloneCondition(condition: ConditionalFormatCondition): ConditionalFormatCondition {
  return projectObjectFields(
    condition,
    CONDITIONAL_FORMAT_CONDITION_FIELD_CLONERS[condition.type],
  );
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

type ConditionalFormatRuleFieldCloners = {
  [Field in keyof ConditionalFormatRule]-?: {
    clone: (value: ConditionalFormatRule[Field]) => ConditionalFormatRule[Field];
  };
};

/** Runtime clone implementation, exhaustive over every durable rule field. */
const CONDITIONAL_FORMAT_RULE_FIELD_CLONERS = {
  id: { clone: (value) => value },
  formulaAnchor: { clone: (value) => value ? { ...value } : undefined },
  ranges: {
    clone: (value) => value.map((range) => ({
      start: { ...range.start },
      end: { ...range.end },
      ...(range.sheet ? { sheet: range.sheet } : {}),
    })),
  },
  priority: {
    clone: (value) => Number.isFinite(value) ? value : 0,
  },
  stopIfTrue: { clone: (value) => value },
  scope: {
    clone: (value) => value
      ? {
          kind: "pivotTableValues",
          pivotTableId: value.pivotTableId,
          measureId: value.measureId,
        }
      : undefined,
  },
  condition: { clone: (value) => cloneCondition(value) },
  format: { clone: (value) => normalizeConcreteCellFormat(value) ?? {} },
} satisfies ConditionalFormatRuleFieldCloners;

type ConditionalFormatRuleField = keyof typeof CONDITIONAL_FORMAT_RULE_FIELD_CLONERS;

const CONDITIONAL_FORMAT_RULE_FIELDS = Object.keys(
  CONDITIONAL_FORMAT_RULE_FIELD_CLONERS,
) as ConditionalFormatRuleField[];

function cloneConditionalFormatRuleField<Field extends ConditionalFormatRuleField>(
  field: Field,
  value: ConditionalFormatRule[Field],
): ConditionalFormatRule[Field] {
  const descriptor = CONDITIONAL_FORMAT_RULE_FIELD_CLONERS[field] as unknown as {
    clone: (candidate: ConditionalFormatRule[Field]) => ConditionalFormatRule[Field];
  };
  return descriptor.clone(value);
}

export function cloneConditionalFormatRule(
  rule: ConditionalFormatRule,
): ConditionalFormatRule {
  const result: Partial<ConditionalFormatRule> = {};
  const mutableResult = result as Record<ConditionalFormatRuleField, unknown>;
  for (const field of CONDITIONAL_FORMAT_RULE_FIELDS) {
    const value = rule[field];
    if (value !== undefined) {
      mutableResult[field] = cloneConditionalFormatRuleField(field, value);
    }
  }
  return result as ConditionalFormatRule;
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
  if (input.formulaAnchor !== undefined && (!input.formulaAnchor
    || ![input.formulaAnchor.row, input.formulaAnchor.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER))) return null;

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

  const format = normalizeConcreteCellFormat(input.format)
    ?? (condition.type === "colorScale"
      ? normalizeConcreteCellFormat({ bgColor: condition.minColor })
      : condition.type === "dataBar" || condition.type === "iconSet"
        ? {}
        // An explicitly empty style still participates in priority/stopIfTrue.
        : input.format && Object.keys(input.format).length === 0 ? {} : undefined);
  if (!format) return null;

  return {
    id,
    ranges,
    ...(input.formulaAnchor ? { formulaAnchor: { ...input.formulaAnchor } } : {}),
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

/** Own and seal normalized rules once per immutable evaluation snapshot.
 * Evaluators recognize only these privately registered rule sets as prepared;
 * freezing a caller's outer array alone does not establish deep immutability. */
export function prepareConditionalFormatRules(rules: ConditionalFormatRule[] | undefined,
  options: ConditionalFormatNormalizationOptions = {}): DeepReadonly<ConditionalFormatRule[]> {
  const prepared = cloneConditionalFormatRules(normalizeConditionalFormatRules(rules, options));
  function seal(value: unknown): void {
    if (!value || typeof value !== "object" || Object.isFrozen(value)) return;
    for (const child of Object.values(value)) seal(child);
    Object.freeze(value);
  }
  seal(prepared);
  preparedRuleSets.add(prepared);
  return prepared;
}

export function getNormalizedConditionalFormatRules(
  rules: ConditionalFormatRule[] | undefined,
): ConditionalFormatRule[] {
  if (!rules?.length) return EMPTY_CONDITIONAL_FORMAT_RULES;
  if (preparedRuleSets.has(rules)) return rules;

  // Legacy callers may mutate nested rules without replacing the array. Their
  // plain-data content, not array identity alone, determines cache validity.
  const fingerprint = JSON.stringify(rules);
  const cached = normalizedConditionalFormatRulesCache.get(rules);
  if (cached?.fingerprint === fingerprint) return cached.rules;

  const normalized = normalizeConditionalFormatRules(rules);
  normalizedConditionalFormatRulesCache.set(rules, {fingerprint, rules: normalized});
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
