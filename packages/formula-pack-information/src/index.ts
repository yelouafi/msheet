import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { INFORMATION_FUNCTIONS } from "./information";
import { INFORMATION_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { INFORMATION_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-information",
  functions: INFORMATION_FUNCTIONS,
  localeBundles: INFORMATION_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: INFORMATION_FORMULA_FUNCTION_SIGNATURES,
};
