import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { DATE_FUNCTIONS } from "./date";
import { DATE_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { DATE_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-date",
  functions: DATE_FUNCTIONS,
  localeBundles: DATE_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: DATE_FORMULA_FUNCTION_SIGNATURES,
};
