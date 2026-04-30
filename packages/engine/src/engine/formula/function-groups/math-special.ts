import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-math";
import type { FormulaFunctionDefinition } from "../function-definition";

const MATH_SPECIAL_FUNCTION_IDS = new Set([
  "erf",
  "erf.precise",
  "erfc",
  "erfc.precise",
  "gammaln",
  "gammaln.precise",
]);

export const MATH_SPECIAL_FUNCTIONS = (FORMULA_FUNCTION_PACK.functions ?? []).filter(
  (definition) => MATH_SPECIAL_FUNCTION_IDS.has(definition.id),
) as readonly FormulaFunctionDefinition[];
