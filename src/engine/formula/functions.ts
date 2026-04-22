import type {
  FormulaFunctionDefinition,
} from "./function-definition";
import type { SupportedFormulaLocale } from "./formula-locale";
import {
  getFunctionDisplayName,
  getFunctionParseNames,
  resolveFunctionId,
} from "./function-locale-registry";
import { getCoreFunctionSignature } from "./function-signature-registry";
import { AGGREGATE_FUNCTIONS } from "./function-groups/aggregates";
import { CONVERSION_FUNCTIONS } from "./function-groups/conversion";
import { DATE_FUNCTIONS } from "./function-groups/date";
import { FORMATTING_FUNCTIONS } from "./function-groups/formatting";
import { INFORMATION_FUNCTIONS } from "./function-groups/information";
import { LOGICAL_FUNCTIONS } from "./function-groups/logical";
import { TEXT_FUNCTIONS } from "./function-groups/text";
import { MATH_FUNCTIONS } from "./function-groups/math";
import { MATH_SPECIAL_FUNCTIONS } from "./function-groups/math-special";
import { LOOKUP_FUNCTIONS } from "./function-groups/lookup";
import { LOOKUP_EXTRAS_FUNCTIONS } from "./function-groups/lookup-extras";
import { STATISTICS_REGRESSION_FUNCTIONS } from "./function-groups/statistics-regression";
import { STATISTICS_DESCRIPTIVE_FUNCTIONS } from "./function-groups/statistics-descriptive";
import { STATISTICS_PERCENTILES_FUNCTIONS } from "./function-groups/statistics-percentiles";
import { STATISTICS_TREND_FUNCTIONS } from "./function-groups/statistics-trend";
import { STATISTICS_DISTRIBUTIONS_CORE_FUNCTIONS } from "./function-groups/statistics-distributions-core";
import { FINANCIAL_FUNCTIONS } from "./function-groups/financial";
import { FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS } from "./function-groups/financial-tvm-follow-ons";
import { FINANCIAL_DEPRECIATION_FUNCTIONS } from "./function-groups/financial-depreciation";
import { ARRAY_REDUCERS_FUNCTIONS } from "./function-groups/array-reducers";
import { ENGINEERING_CONVERT_FUNCTIONS } from "./function-groups/engineering-convert";
import { ENGINEERING_COMPLEX_CORE_FUNCTIONS } from "./function-groups/engineering-complex-core";
import { ENGINEERING_BESSEL_FUNCTIONS } from "./function-groups/engineering-bessel";
import { MATRIX_ALGEBRA_FUNCTIONS } from "./function-groups/matrix-algebra";
import { DATABASE_FUNCTIONS } from "./function-groups/database";

const RAW_FUNCTION_DEFINITIONS: FormulaFunctionDefinition[] = [
  ...AGGREGATE_FUNCTIONS,
  ...CONVERSION_FUNCTIONS,
  ...DATE_FUNCTIONS,
  ...FORMATTING_FUNCTIONS,
  ...INFORMATION_FUNCTIONS,
  ...LOOKUP_FUNCTIONS,
  ...LOOKUP_EXTRAS_FUNCTIONS,
  ...LOGICAL_FUNCTIONS,
  ...TEXT_FUNCTIONS,
  ...MATH_FUNCTIONS,
  ...MATH_SPECIAL_FUNCTIONS,
  ...STATISTICS_REGRESSION_FUNCTIONS,
  ...STATISTICS_DESCRIPTIVE_FUNCTIONS,
  ...STATISTICS_PERCENTILES_FUNCTIONS,
  ...STATISTICS_TREND_FUNCTIONS,
  ...STATISTICS_DISTRIBUTIONS_CORE_FUNCTIONS,
  ...FINANCIAL_FUNCTIONS,
  ...FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS,
  ...FINANCIAL_DEPRECIATION_FUNCTIONS,
  ...ARRAY_REDUCERS_FUNCTIONS,
  ...ENGINEERING_CONVERT_FUNCTIONS,
  ...ENGINEERING_COMPLEX_CORE_FUNCTIONS,
  ...ENGINEERING_BESSEL_FUNCTIONS,
  ...MATRIX_ALGEBRA_FUNCTIONS,
  ...DATABASE_FUNCTIONS,
];

export const FUNCTION_DEFINITIONS: FormulaFunctionDefinition[] = RAW_FUNCTION_DEFINITIONS.map((definition) => {
  const signature = getCoreFunctionSignature(definition.id);
  return signature
    ? { ...definition, signature }
    : definition;
});

const FUNCTIONS_BY_ID = new Map<string, FormulaFunctionDefinition>();
const FUNCTIONS_BY_CANONICAL_NAME = new Map<string, FormulaFunctionDefinition>();

for (const definition of FUNCTION_DEFINITIONS) {
  FUNCTIONS_BY_ID.set(definition.id, definition);
  registerFunctionName(definition.canonicalName, definition);
}

function registerFunctionName(
  name: string,
  definition: FormulaFunctionDefinition,
): void {
  const key = normalizeFunctionName(name);
  if (!key || FUNCTIONS_BY_CANONICAL_NAME.has(key)) return;
  FUNCTIONS_BY_CANONICAL_NAME.set(key, definition);
}

function normalizeFunctionName(name: string): string {
  return name.trim().toUpperCase();
}

export function resolveFunctionDefinition(
  name: string,
): FormulaFunctionDefinition | undefined {
  const canonicalDefinition = FUNCTIONS_BY_CANONICAL_NAME.get(normalizeFunctionName(name));
  if (canonicalDefinition) return canonicalDefinition;

  const functionId = resolveFunctionId(name);
  return functionId ? FUNCTIONS_BY_ID.get(functionId) : undefined;
}

export function getFunctionDefinition(
  functionId: string | null | undefined,
): FormulaFunctionDefinition | undefined {
  if (!functionId) return undefined;
  return FUNCTIONS_BY_ID.get(functionId);
}

export function getLocalizedFunctionName(
  functionId: string,
  locale: SupportedFormulaLocale = "en",
): string | null {
  const definition = getFunctionDefinition(functionId);
  if (!definition) return null;
  return getFunctionDisplayName(functionId, locale) ?? definition.canonicalName;
}

export function getFunctionSearchNames(
  functionId: string,
): string[] {
  const definition = getFunctionDefinition(functionId);
  if (!definition) return [];

  return Array.from(new Set([
    definition.canonicalName,
    ...getFunctionParseNames(functionId),
  ]));
}
