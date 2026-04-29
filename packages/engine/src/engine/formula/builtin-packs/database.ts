import { DATABASE_FUNCTIONS } from "../function-groups/database";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_DATABASE_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-database",
  DATABASE_FUNCTIONS,
);
