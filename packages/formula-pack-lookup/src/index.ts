import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { LOOKUP_FUNCTIONS } from "./lookup";
import { LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { LOOKUP_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export type { FormulaFunctionPack } from "@msheet/formula/function-pack";
export { LOOKUP_FUNCTIONS } from "./lookup";
export { LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
export { LOOKUP_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const LOOKUP_FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-lookup",
  functions: LOOKUP_FUNCTIONS,
  localeBundles: LOOKUP_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: LOOKUP_FORMULA_FUNCTION_SIGNATURES,
};
