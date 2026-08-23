import type { NumericBackend } from "@msheet/core/numeric";
import type { DeepReadonly } from "@msheet/core/readonly";
import type {
  CellFormat,
  ConditionalFormatRule,
  NamedRange,
  Worksheet,
} from "@msheet/core/types";
import type { DateOrderPreference } from "@msheet/core/temporal";
import type { FormulaFunctionRegistryReadView } from "@msheet/formula/function-registry";

export interface ConditionalFormatRuleInput {
  id?: string;
  ranges: ConditionalFormatRule["ranges"];
  priority?: number;
  stopIfTrue?: boolean;
  scope?: ConditionalFormatRule["scope"];
  condition: ConditionalFormatRule["condition"];
  format: Partial<CellFormat>;
}

export interface ConditionalFormatEvaluationOptions {
  sheets?: DeepReadonly<Record<string, Worksheet>>;
  sheetOrder?: readonly string[];
  namedRanges?: DeepReadonly<Record<string, NamedRange>>;
  cache?: ConditionalFormatEvaluationCache;
  numeric?: NumericBackend;
  locale?: string;
  dateOrderPreference?: DateOrderPreference;
  decimalSeparator?: string;
  thousandsSeparator?: string;
  now?: Date;
  functionRegistry?: FormulaFunctionRegistryReadView;
  workbookName?: string;
}

export interface ConditionalFormatEvaluationCache {
  duplicateValueCounts: WeakMap<ConditionalFormatRule, Map<string, number>>;
  colorScaleStats: WeakMap<ConditionalFormatRule, ConditionalFormatColorScaleStats | null>;
  dataBarStats: WeakMap<ConditionalFormatRule, ConditionalFormatDataBarStats | null>;
  iconSetStats: WeakMap<ConditionalFormatRule, ConditionalFormatIconSetStats | null>;
  rankedValueCutoffs: WeakMap<ConditionalFormatRule, number | null>;
  averageValues: WeakMap<ConditionalFormatRule, number | null>;
}

export interface ConditionalFormatNormalizationOptions {
  functionRegistry?: FormulaFunctionRegistryReadView;
}

export interface ConditionalFormatColorScaleStats {
  min: number;
  mid: number;
  max: number;
}

export interface ConditionalFormatDataBarStats {
  min: number;
  max: number;
  axisRatio: number;
}

export interface ConditionalFormatIconSetStats {
  low: number;
  high: number;
}
