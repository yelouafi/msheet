import { STATISTICS_DESCRIPTIVE_FUNCTIONS } from "../function-groups/statistics-descriptive";
import { STATISTICS_DISTRIBUTIONS_CORE_FUNCTIONS } from "../function-groups/statistics-distributions-core";
import { STATISTICS_PERCENTILES_FUNCTIONS } from "../function-groups/statistics-percentiles";
import { STATISTICS_REGRESSION_FUNCTIONS } from "../function-groups/statistics-regression";
import { STATISTICS_TREND_FUNCTIONS } from "../function-groups/statistics-trend";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_STATISTICS_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-statistics",
  [
    ...STATISTICS_REGRESSION_FUNCTIONS,
    ...STATISTICS_DESCRIPTIVE_FUNCTIONS,
    ...STATISTICS_PERCENTILES_FUNCTIONS,
    ...STATISTICS_TREND_FUNCTIONS,
    ...STATISTICS_DISTRIBUTIONS_CORE_FUNCTIONS,
  ],
);
