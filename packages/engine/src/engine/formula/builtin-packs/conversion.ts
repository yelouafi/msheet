import { CONVERSION_FUNCTIONS } from "../function-groups/conversion";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_CONVERSION_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-conversion",
  CONVERSION_FUNCTIONS,
);
