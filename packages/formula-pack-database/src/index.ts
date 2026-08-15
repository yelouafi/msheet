import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { DATABASE_FUNCTIONS } from "./database";
import { DATABASE_FORMULA_FUNCTION_LOCALE_BUNDLES } from "./locales/index";
import { DATABASE_FORMULA_FUNCTION_SIGNATURES } from "./signatures";

export const FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-database",
  functions: DATABASE_FUNCTIONS,
  localeBundles: DATABASE_FORMULA_FUNCTION_LOCALE_BUNDLES,
  signatures: DATABASE_FORMULA_FUNCTION_SIGNATURES,
};
