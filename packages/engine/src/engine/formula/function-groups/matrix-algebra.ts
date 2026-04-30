import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-matrix-algebra";
import type { FormulaFunctionDefinition } from "../function-definition";

export const MATRIX_ALGEBRA_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
