import { ARRAY_REDUCERS_FUNCTIONS } from "../function-groups/array-reducers";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_ARRAY_REDUCERS_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-array-reducers",
  ARRAY_REDUCERS_FUNCTIONS,
);
