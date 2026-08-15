import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { FINANCIAL_FORMULA_FUNCTIONS } from "./functions";
import { FINANCIAL_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { FINANCIAL_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-financial",
  functions: FINANCIAL_FORMULA_FUNCTIONS,
  localeBundles: FINANCIAL_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: FINANCIAL_FORMULA_FUNCTION_SIGNATURES,
};
