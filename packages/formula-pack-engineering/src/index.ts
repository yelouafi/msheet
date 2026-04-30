import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { ENGINEERING_BESSEL_FUNCTIONS } from "./engineering-bessel";
import { ENGINEERING_COMPLEX_CORE_FUNCTIONS } from "./engineering-complex-core";
import { ENGINEERING_CONVERT_FUNCTIONS } from "./engineering-convert";
import { ENGINEERING_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { ENGINEERING_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

const ENGINEERING_FUNCTIONS = [
  ...ENGINEERING_CONVERT_FUNCTIONS,
  ...ENGINEERING_COMPLEX_CORE_FUNCTIONS,
  ...ENGINEERING_BESSEL_FUNCTIONS,
];

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-engineering",
  functions: ENGINEERING_FUNCTIONS,
  localeBundles: ENGINEERING_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: ENGINEERING_FORMULA_FUNCTION_SIGNATURES,
};
