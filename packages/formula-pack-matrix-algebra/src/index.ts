import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { MATRIX_ALGEBRA_FUNCTIONS } from "./matrix-algebra";
import { MATRIX_ALGEBRA_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { MATRIX_ALGEBRA_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-matrix-algebra",
  functions: MATRIX_ALGEBRA_FUNCTIONS,
  localeBundles: MATRIX_ALGEBRA_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: MATRIX_ALGEBRA_FORMULA_FUNCTION_SIGNATURES,
};
