import { AGGREGATE_FUNCTIONS } from "../function-groups/aggregates";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_AGGREGATES_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-aggregates",
  AGGREGATE_FUNCTIONS,
);
