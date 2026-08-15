import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { ARRAY_FUNCTIONS } from "./array";
import { ARRAY_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { ARRAY_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-array",
  functions: ARRAY_FUNCTIONS,
  localeBundles: ARRAY_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: ARRAY_FORMULA_FUNCTION_SIGNATURES,
};
