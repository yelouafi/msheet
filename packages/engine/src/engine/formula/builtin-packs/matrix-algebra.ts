import { MATRIX_ALGEBRA_FUNCTIONS } from "../function-groups/matrix-algebra";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_MATRIX_ALGEBRA_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-matrix-algebra",
  MATRIX_ALGEBRA_FUNCTIONS,
);
