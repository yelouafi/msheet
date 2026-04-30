import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-conversion";
import type { FormulaFunctionDefinition } from "../function-definition";

export const CONVERSION_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
