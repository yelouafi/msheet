import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";
import { EN_CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLE } from "./en";
import { FR_CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLE } from "./fr";

export const CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLES: readonly FormulaFunctionLocaleBundle[] = [
  EN_CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLE,
  FR_CONVERSION_FORMULA_FUNCTION_LOCALE_BUNDLE,
];
