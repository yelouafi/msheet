import type { FormulaFunctionPack } from "@msheet/formula/function-pack";
import { ARRAY_FUNCTIONS } from "./array";
import {
  ARRAY_FORMULA_FUNCTION_SIGNATURES,
  GENERATED_ARRAY_FORMULA_FUNCTION_SIGNATURES,
} from "./signatures";

export type { FormulaFunctionPack } from "@msheet/formula/function-pack";
export { ARRAY_FUNCTIONS } from "./array";
export {
  ARRAY_FORMULA_FUNCTION_SIGNATURES,
  GENERATED_ARRAY_FORMULA_FUNCTION_SIGNATURES,
} from "./signatures";

export const ARRAY_FORMULA_FUNCTION_PACK: FormulaFunctionPack = {
  name: "builtin-array",
  functions: ARRAY_FUNCTIONS,
  signatures: {
    ...GENERATED_ARRAY_FORMULA_FUNCTION_SIGNATURES,
    ...ARRAY_FORMULA_FUNCTION_SIGNATURES,
  },
};
