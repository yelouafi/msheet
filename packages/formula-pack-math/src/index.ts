import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { MATH_FUNCTIONS } from "./math";
import { MATH_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { MATH_SPECIAL_FUNCTIONS } from "./math-special";
import { MATH_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export type { FormulaFunctionPack } from "@msheet/formula/function-pack";
export { MATH_FUNCTIONS } from "./math";
export { MATH_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
export { MATH_SPECIAL_FUNCTIONS } from "./math-special";
export { MATH_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const MATH_FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-math",
  functions: [
    ...MATH_FUNCTIONS,
    ...MATH_SPECIAL_FUNCTIONS,
  ],
  localeBundles: MATH_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: MATH_FORMULA_FUNCTION_SIGNATURES,
};
