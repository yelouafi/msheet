import { createBuiltinFormulaFunctionPack } from "@msheet/formula/builtin-packs/shared";
import { MATH_FUNCTIONS } from "./math";
import { MATH_SPECIAL_FUNCTIONS } from "./math-special";

export type { FormulaFunctionPack } from "@msheet/formula/function-pack";
export { MATH_FUNCTIONS } from "./math";
export { MATH_SPECIAL_FUNCTIONS } from "./math-special";

export const MATH_FORMULA_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-math",
  [
    ...MATH_FUNCTIONS,
    ...MATH_SPECIAL_FUNCTIONS,
  ],
);
