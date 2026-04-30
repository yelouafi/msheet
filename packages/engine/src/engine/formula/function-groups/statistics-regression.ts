import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-statistics";
import type { FormulaFunctionDefinition } from "../function-definition";

const STATISTICS_REGRESSION_FUNCTION_IDS = new Set([
  "var_s",
  "var_p",
  "stdev_s",
  "stdev_p",
  "covariance_p",
  "covariance_s",
  "correl",
  "rsq",
  "slope",
  "intercept",
  "steyx",
  "fisher",
  "fisherinv",
]);

export const STATISTICS_REGRESSION_FUNCTIONS = (FORMULA_FUNCTION_PACK.functions ?? []).filter(
  (definition) => STATISTICS_REGRESSION_FUNCTION_IDS.has(definition.id),
) as readonly FormulaFunctionDefinition[];
