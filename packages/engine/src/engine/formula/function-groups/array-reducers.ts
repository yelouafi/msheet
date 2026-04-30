import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-array-reducers";
import type { FormulaFunctionDefinition } from "../function-definition";

export const ARRAY_REDUCERS_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
