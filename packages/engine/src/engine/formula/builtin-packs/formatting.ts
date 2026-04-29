import { FORMATTING_FUNCTIONS } from "../function-groups/formatting";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_FORMATTING_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-formatting",
  FORMATTING_FUNCTIONS,
);
