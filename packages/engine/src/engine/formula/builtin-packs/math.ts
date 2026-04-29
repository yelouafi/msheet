import { MATH_SPECIAL_FUNCTIONS } from "../function-groups/math-special";
import { MATH_FUNCTIONS } from "../function-groups/math";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_MATH_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-math",
  [
    ...MATH_FUNCTIONS,
    ...MATH_SPECIAL_FUNCTIONS,
  ],
);
