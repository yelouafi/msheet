import { DATE_FUNCTIONS } from "../function-groups/date";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_DATE_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-date",
  DATE_FUNCTIONS,
);
