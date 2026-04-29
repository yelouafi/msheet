import type { FormulaFunctionDefinition } from "./function-definition";
import type { FormulaFunctionPack } from "./function-pack";
import { BUILTIN_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./function-locales";
import { CORE_FUNCTION_SIGNATURES_BY_ID } from "./function-signature-registry";
import { AGGREGATE_FUNCTIONS } from "./function-groups/aggregates";
import { ARRAY_REDUCERS_FUNCTIONS } from "./function-groups/array-reducers";
import { CONVERSION_FUNCTIONS } from "./function-groups/conversion";
import { DATABASE_FUNCTIONS } from "./function-groups/database";
import { DATE_FUNCTIONS } from "./function-groups/date";
import { ENGINEERING_BESSEL_FUNCTIONS } from "./function-groups/engineering-bessel";
import { ENGINEERING_COMPLEX_CORE_FUNCTIONS } from "./function-groups/engineering-complex-core";
import { ENGINEERING_CONVERT_FUNCTIONS } from "./function-groups/engineering-convert";
import { FINANCIAL_DEPRECIATION_FUNCTIONS } from "./function-groups/financial-depreciation";
import { FINANCIAL_TVM_FOLLOW_ONS_FUNCTIONS } from "./function-groups/financial-tvm-follow-ons";
import { FINANCIAL_FUNCTIONS } from "./function-groups/financial";
import { FORMATTING_FUNCTIONS } from "./function-groups/formatting";
import { INFORMATION_FUNCTIONS } from "./function-groups/information";
import { LOGICAL_FUNCTIONS } from "./function-groups/logical";
import { LOOKUP_EXTRAS_FUNCTIONS } from "./function-groups/lookup-extras";
import { LOOKUP_FUNCTIONS } from "./function-groups/lookup";
import { MATH_SPECIAL_FUNCTIONS } from "./function-groups/math-special";
import { MATH_FUNCTIONS } from "./function-groups/math";
import { MATRIX_ALGEBRA_FUNCTIONS } from "./function-groups/matrix-algebra";
import { STATISTICS_DESCRIPTIVE_FUNCTIONS } from "./function-groups/statistics-descriptive";
import { STATISTICS_DISTRIBUTIONS_CORE_FUNCTIONS } from "./function-groups/statistics-distributions-core";
import { STATISTICS_PERCENTILES_FUNCTIONS } from "./function-groups/statistics-percentiles";
import { STATISTICS_REGRESSION_FUNCTIONS } from "./function-groups/statistics-regression";
import { STATISTICS_TREND_FUNCTIONS } from "./function-groups/statistics-trend";
import { TEXT_FUNCTIONS } from "./function-groups/text";

export const BUILTIN_FORMULA_FUNCTION_DEFINITIONS: readonly FormulaFunctionDefinition[] = [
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

export const BUILTIN_FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin",
  functions: BUILTIN_FORMULA_FUNCTION_DEFINITIONS,
  localeBundles: BUILTIN_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: CORE_FUNCTION_SIGNATURES_BY_ID,
};
