import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { TEXT_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { TEXT_FORMULA_FUNCTION_SIGNATURES } from "./signatures";
import { TEXT_FUNCTIONS } from "./text";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-text",
  functions: TEXT_FUNCTIONS,
  localeBundles: TEXT_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: TEXT_FORMULA_FUNCTION_SIGNATURES,
};
