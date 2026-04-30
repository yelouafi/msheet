import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { ARRAY_REDUCERS_FUNCTIONS } from "./array-reducers";
import { ARRAY_REDUCERS_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { ARRAY_REDUCERS_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-array-reducers",
  functions: ARRAY_REDUCERS_FUNCTIONS,
  localeBundles: ARRAY_REDUCERS_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: ARRAY_REDUCERS_FORMULA_FUNCTION_SIGNATURES,
};
