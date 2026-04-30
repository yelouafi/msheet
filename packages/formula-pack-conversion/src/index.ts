import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { CONVERSION_FUNCTIONS } from "./conversion";
import { CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { CONVERSION_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-conversion",
  functions: CONVERSION_FUNCTIONS,
  localeBundles: CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: CONVERSION_FORMULA_FUNCTION_SIGNATURES,
};
