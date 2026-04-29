import { INFORMATION_FUNCTIONS } from "../function-groups/information";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_INFORMATION_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-information",
  INFORMATION_FUNCTIONS,
);
