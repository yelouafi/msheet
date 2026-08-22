import type {
  ConditionalFormatColorScaleStop,
  ConditionalFormatCondition,
  ConditionalFormatFormulaOperand,
  ConditionalFormatIconSetThreshold,
  ConditionalFormatRule,
} from "@msheet/core/types";

type UnionKeys<Union> = Union extends unknown ? keyof Union : never;
type UnionFieldValue<Union, Field extends PropertyKey> = Union extends unknown
  ? Field extends keyof Union ? Union[Field] : never
  : never;
type FieldRewriters<Source extends object> = {
  [Field in UnionKeys<Source>]-?: (
    source: Source,
    rewriteFormula: (formula: string) => string,
  ) => UnionFieldValue<Source, Field> | undefined;
};

function rewriteObjectFields<Source extends object>(
  source: Source,
  rewriters: object,
  rewriteFormula: (formula: string) => string,
): Source {
  const result: Record<string, unknown> = {};
  const runtimeRewriters = rewriters as Record<
    string,
    (candidate: Source, rewrite: (formula: string) => string) => unknown
  >;
  for (const [field, rewrite] of Object.entries(runtimeRewriters)) {
    const value = rewrite(source, rewriteFormula);
    if (value !== undefined) result[field] = value;
  }
  return result as Source;
}

export function rewriteFormulaOperand<T>(
  operand: T,
  rewriteFormula: (formula: string) => string,
): T {
  if (typeof operand !== "object" || operand === null) return operand;
  const candidate = operand as { kind?: unknown; formula?: unknown };
  if (candidate.kind !== "formula" || typeof candidate.formula !== "string") return operand;
  return { ...candidate, formula: rewriteFormula(candidate.formula) } as T;
}

const FORMULA_OPERAND_FIELD_REWRITERS = {
  kind: () => "formula" as const,
  formula: (operand, rewriteFormula) => rewriteFormula(operand.formula),
} satisfies FieldRewriters<ConditionalFormatFormulaOperand>;

function rewriteConditionalFormatFormulaOperand(
  operand: ConditionalFormatFormulaOperand,
  rewriteFormula: (formula: string) => string,
): ConditionalFormatFormulaOperand {
  return rewriteObjectFields(operand, FORMULA_OPERAND_FIELD_REWRITERS, rewriteFormula);
}

function rewriteConditionalFormatOperand<T>(
  operand: T,
  rewriteFormula: (formula: string) => string,
): T {
  return typeof operand === "object"
    && operand !== null
    && (operand as { kind?: unknown }).kind === "formula"
      ? rewriteConditionalFormatFormulaOperand(
        operand as unknown as ConditionalFormatFormulaOperand,
        rewriteFormula,
      ) as T
    : operand;
}

type ColorScaleStopFieldRewriters = {
  [Type in ConditionalFormatColorScaleStop["type"]]: FieldRewriters<
    Extract<ConditionalFormatColorScaleStop, { type: Type }>
  >;
};
const COLOR_SCALE_STOP_FIELD_REWRITERS = {
  min: { type: () => "min" as const },
  mid: { type: () => "mid" as const },
  max: { type: () => "max" as const },
  number: { type: () => "number" as const, value: (stop) => stop.value },
  percent: { type: () => "percent" as const, value: (stop) => stop.value },
  percentile: { type: () => "percentile" as const, value: (stop) => stop.value },
  formula: {
    type: () => "formula" as const,
    value: (stop, rewriteFormula) => rewriteConditionalFormatFormulaOperand(
      stop.value,
      rewriteFormula,
    ),
  },
} satisfies ColorScaleStopFieldRewriters;

function rewriteColorScaleStop<Stop extends ConditionalFormatColorScaleStop>(
  stop: Stop,
  rewriteFormula: (formula: string) => string,
): Stop {
  return rewriteObjectFields(stop, COLOR_SCALE_STOP_FIELD_REWRITERS[stop.type], rewriteFormula);
}

type IconSetThresholdFieldRewriters = {
  [Type in ConditionalFormatIconSetThreshold["type"]]: FieldRewriters<
    Extract<ConditionalFormatIconSetThreshold, { type: Type }>
  >;
};
const ICON_SET_THRESHOLD_FIELD_REWRITERS = {
  number: {
    type: () => "number" as const,
    value: (threshold, rewriteFormula) => rewriteConditionalFormatOperand(
      threshold.value,
      rewriteFormula,
    ),
    inclusive: (threshold) => threshold.inclusive,
  },
  percent: {
    type: () => "percent" as const,
    value: (threshold, rewriteFormula) => rewriteConditionalFormatOperand(
      threshold.value,
      rewriteFormula,
    ),
    inclusive: (threshold) => threshold.inclusive,
  },
  percentile: {
    type: () => "percentile" as const,
    value: (threshold, rewriteFormula) => rewriteConditionalFormatOperand(
      threshold.value,
      rewriteFormula,
    ),
    inclusive: (threshold) => threshold.inclusive,
  },
  formula: {
    type: () => "formula" as const,
    value: (threshold, rewriteFormula) => rewriteConditionalFormatFormulaOperand(
      threshold.value,
      rewriteFormula,
    ),
    inclusive: (threshold) => threshold.inclusive,
  },
} satisfies IconSetThresholdFieldRewriters;

function rewriteIconSetThreshold(
  threshold: ConditionalFormatIconSetThreshold,
  rewriteFormula: (formula: string) => string,
): ConditionalFormatIconSetThreshold {
  return rewriteObjectFields(
    threshold,
    ICON_SET_THRESHOLD_FIELD_REWRITERS[threshold.type],
    rewriteFormula,
  );
}

type ConditionalFormatConditionFieldRewriters = {
  [Type in ConditionalFormatCondition["type"]]: FieldRewriters<
    Extract<ConditionalFormatCondition, { type: Type }>
  >;
};

/** Runtime formula policy, exhaustive over every field of every condition variant. */
const CONDITIONAL_FORMAT_CONDITION_FIELD_REWRITERS = {
  cellValue: {
    type: () => "cellValue" as const,
    operator: (condition) => condition.operator,
    value: (condition, rewriteFormula) => rewriteConditionalFormatOperand(
      condition.value,
      rewriteFormula,
    ),
    value2: (condition, rewriteFormula) => "value2" in condition
      ? rewriteConditionalFormatOperand(condition.value2, rewriteFormula)
      : undefined,
  },
  text: {
    type: () => "text" as const,
    operator: (condition) => condition.operator,
    value: (condition, rewriteFormula) => rewriteConditionalFormatOperand(
      condition.value,
      rewriteFormula,
    ),
  },
  blank: { type: () => "blank" as const, operator: (condition) => condition.operator },
  error: { type: () => "error" as const, operator: (condition) => condition.operator },
  duplicateValues: {
    type: () => "duplicateValues" as const,
    operator: (condition) => condition.operator,
  },
  colorScale: {
    type: () => "colorScale" as const,
    minColor: (condition) => condition.minColor,
    min: (condition, rewriteFormula) => condition.min
      ? rewriteColorScaleStop(condition.min, rewriteFormula)
      : undefined,
    midColor: (condition) => condition.midColor,
    mid: (condition, rewriteFormula) => condition.mid
      ? rewriteColorScaleStop(condition.mid, rewriteFormula)
      : undefined,
    maxColor: (condition) => condition.maxColor,
    max: (condition, rewriteFormula) => condition.max
      ? rewriteColorScaleStop(condition.max, rewriteFormula)
      : undefined,
  },
  dataBar: {
    type: () => "dataBar" as const,
    color: (condition) => condition.color,
    negativeColor: (condition) => condition.negativeColor,
    axisColor: (condition) => condition.axisColor,
    min: (condition, rewriteFormula) => condition.min
      ? rewriteColorScaleStop(condition.min, rewriteFormula)
      : undefined,
    max: (condition, rewriteFormula) => condition.max
      ? rewriteColorScaleStop(condition.max, rewriteFormula)
      : undefined,
    showValue: (condition) => condition.showValue,
  },
  iconSet: {
    type: () => "iconSet" as const,
    iconSet: (condition) => condition.iconSet,
    thresholds: (condition, rewriteFormula) => [
      rewriteIconSetThreshold(condition.thresholds[0], rewriteFormula),
      rewriteIconSetThreshold(condition.thresholds[1], rewriteFormula),
    ],
    reverse: (condition) => condition.reverse,
    showValue: (condition) => condition.showValue,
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
    formula: (condition, rewriteFormula) => rewriteFormula(condition.formula),
  },
  date: {
    type: () => "date" as const,
    operator: (condition) => condition.operator,
    value: (condition, rewriteFormula) => "value" in condition
      ? rewriteConditionalFormatOperand(condition.value, rewriteFormula)
      : undefined,
  },
} satisfies ConditionalFormatConditionFieldRewriters;

/** Canonical exhaustive walker for every formula-bearing CF condition shape. */
export function rewriteConditionalFormatConditionFormulas(
  condition: ConditionalFormatRule["condition"],
  rewriteFormula: (formula: string) => string,
): ConditionalFormatRule["condition"] {
  return rewriteObjectFields(
    condition,
    CONDITIONAL_FORMAT_CONDITION_FIELD_REWRITERS[condition.type],
    rewriteFormula,
  );
}
