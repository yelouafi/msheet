import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-engineering";
import type { FormulaFunctionDefinition } from "../function-definition";

const ENGINEERING_BESSEL_FUNCTION_IDS = new Set([
  "besseli",
  "besselj",
  "besselk",
  "bessely",
]);

export const ENGINEERING_BESSEL_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []).filter((definition) => (
    ENGINEERING_BESSEL_FUNCTION_IDS.has(definition.id)
  )) as readonly FormulaFunctionDefinition[];
