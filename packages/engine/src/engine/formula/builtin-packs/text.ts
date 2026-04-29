import { TEXT_FUNCTIONS } from "../function-groups/text";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_TEXT_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-text",
  TEXT_FUNCTIONS,
);
