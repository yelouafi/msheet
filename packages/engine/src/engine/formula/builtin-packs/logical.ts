import { LOGICAL_FUNCTIONS } from "../function-groups/logical";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_LOGICAL_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-logical",
  LOGICAL_FUNCTIONS,
);
