import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { LOGICAL_FUNCTIONS } from "./logical";
import { LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { LOGICAL_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-logical",
  functions: LOGICAL_FUNCTIONS,
  localeBundles: LOGICAL_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: LOGICAL_FORMULA_FUNCTION_SIGNATURES,
};
