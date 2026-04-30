import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { AGGREGATE_FUNCTIONS } from "./aggregates";
import { AGGREGATES_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { AGGREGATES_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-aggregates",
  functions: AGGREGATE_FUNCTIONS,
  localeBundles: AGGREGATES_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: AGGREGATES_FORMULA_FUNCTION_SIGNATURES,
};
