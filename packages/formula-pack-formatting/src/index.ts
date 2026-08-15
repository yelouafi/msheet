import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { FORMATTING_FUNCTIONS } from "./formatting";
import { FORMATTING_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { FORMATTING_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-formatting",
  functions: FORMATTING_FUNCTIONS,
  localeBundles: FORMATTING_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: FORMATTING_FORMULA_FUNCTION_SIGNATURES,
};
