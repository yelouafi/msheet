import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import {
  REFERENCE_FORMULA_FUNCTION_SIGNATURES,
} from "./signatures";
import { REFERENCE_EXTRAS_FUNCTIONS } from "./reference-extras";
import { REFERENCE_FUNCTIONS } from "./reference";

export type { FormulaFunctionPack } from "@msheet/formula/function-pack";
export { REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
export { REFERENCE_FORMULA_FUNCTION_SIGNATURES } from "./signatures";
export { REFERENCE_EXTRAS_FUNCTIONS } from "./reference-extras";
export { REFERENCE_FUNCTIONS } from "./reference";

export const REFERENCE_FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-reference",
  functions: [
    ...REFERENCE_FUNCTIONS,
    ...REFERENCE_EXTRAS_FUNCTIONS,
  ],
  localeBundles: REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: REFERENCE_FORMULA_FUNCTION_SIGNATURES,
};
