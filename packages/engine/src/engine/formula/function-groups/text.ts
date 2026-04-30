import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-text";
import type { FormulaFunctionDefinition } from "../function-definition";

export const TEXT_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
