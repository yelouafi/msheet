import type {
  FormulaFunctionDefinition,
  SupportedFormulaLocale,
} from "./function-definition";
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

export const FUNCTION_DEFINITIONS: FormulaFunctionDefinition[] = [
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

const FUNCTIONS_BY_ID = new Map<string, FormulaFunctionDefinition>();
const FUNCTIONS_BY_NAME = new Map<string, FormulaFunctionDefinition>();

for (const definition of FUNCTION_DEFINITIONS) {
  FUNCTIONS_BY_ID.set(definition.id, definition);
  registerFunctionName(definition.canonicalName, definition);
  for (const alias of definition.aliases ?? []) {
    registerFunctionName(alias, definition);
  }
  for (const names of Object.values(definition.localizedNames ?? {})) {
    for (const name of names ?? []) {
      registerFunctionName(name, definition);
    }
  }
}

function registerFunctionName(
  name: string,
  definition: FormulaFunctionDefinition,
): void {
  const key = normalizeFunctionName(name);
  if (!key || FUNCTIONS_BY_NAME.has(key)) return;
  FUNCTIONS_BY_NAME.set(key, definition);
}

function normalizeFunctionName(name: string): string {
  return name.trim().toUpperCase();
}

export function resolveFunctionDefinition(
  name: string,
): FormulaFunctionDefinition | undefined {
  return FUNCTIONS_BY_NAME.get(normalizeFunctionName(name));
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
  return definition.localizedNames?.[locale]?.[0] ?? definition.canonicalName;
}
