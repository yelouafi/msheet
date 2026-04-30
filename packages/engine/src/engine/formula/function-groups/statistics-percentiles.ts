import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-statistics";
import type { FormulaFunctionDefinition } from "../function-definition";

const STATISTICS_PERCENTILES_FUNCTION_IDS = new Set([
  "PERCENTILE.INC",
  "PERCENTILE.EXC",
  "PERCENTRANK.INC",
  "PERCENTRANK.EXC",
  "QUARTILE.INC",
  "QUARTILE.EXC",
]);

export const STATISTICS_PERCENTILES_FUNCTIONS = (FORMULA_FUNCTION_PACK.functions ?? []).filter(
  (definition) => STATISTICS_PERCENTILES_FUNCTION_IDS.has(definition.id),
) as readonly FormulaFunctionDefinition[];
