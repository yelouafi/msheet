import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-logical";
import type { FormulaFunctionDefinition } from "../function-definition";

export const LOGICAL_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
