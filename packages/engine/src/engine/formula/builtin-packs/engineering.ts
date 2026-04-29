import { ENGINEERING_BESSEL_FUNCTIONS } from "../function-groups/engineering-bessel";
import { ENGINEERING_COMPLEX_CORE_FUNCTIONS } from "../function-groups/engineering-complex-core";
import { ENGINEERING_CONVERT_FUNCTIONS } from "../function-groups/engineering-convert";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_ENGINEERING_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-engineering",
  [
    ...ENGINEERING_CONVERT_FUNCTIONS,
    ...ENGINEERING_COMPLEX_CORE_FUNCTIONS,
    ...ENGINEERING_BESSEL_FUNCTIONS,
  ],
);
