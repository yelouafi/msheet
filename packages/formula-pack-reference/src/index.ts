import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import {
  REFERENCE_FORMULA_FUNCTION_SIGNATURES,
} from "./signatures";
import { REFERENCE_EXTRAS_FUNCTIONS } from "./reference-extras";
import { REFERENCE_FUNCTIONS } from "./reference";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-reference",
  functions: [
    ...REFERENCE_FUNCTIONS,
    ...REFERENCE_EXTRAS_FUNCTIONS,
  ],
  localeBundles: REFERENCE_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: REFERENCE_FORMULA_FUNCTION_SIGNATURES,
};
