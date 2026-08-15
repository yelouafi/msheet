import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { STATISTICS_FUNCTIONS } from "./functions";
import { STATISTICS_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { STATISTICS_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-statistics",
  functions: STATISTICS_FUNCTIONS,
  localeBundles: STATISTICS_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: STATISTICS_FORMULA_FUNCTION_SIGNATURES,
};
