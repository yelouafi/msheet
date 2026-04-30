import type { FormulaFunctionLocaleBundle } from "@msheet/formula/function-locale-bundle";
import { EN_DATE_FORMULA_FUNCTION_LOCALE_BUNDLE } from "./en";
import { FR_DATE_FORMULA_FUNCTION_LOCALE_BUNDLE } from "./fr";

export const DATE_FORMULA_FUNCTION_LOCALE_BUNDLES: readonly FormulaFunctionLocaleBundle[] = [
  EN_DATE_FORMULA_FUNCTION_LOCALE_BUNDLE,
  FR_DATE_FORMULA_FUNCTION_LOCALE_BUNDLE,
];
