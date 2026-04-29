import { LOOKUP_EXTRAS_FUNCTIONS } from "../function-groups/lookup-extras";
import { LOOKUP_FUNCTIONS } from "../function-groups/lookup";
import { createBuiltinFormulaFunctionPack } from "./shared";

export const BUILTIN_LOOKUP_FUNCTION_PACK = createBuiltinFormulaFunctionPack(
  "builtin-lookup",
  [
    ...LOOKUP_FUNCTIONS,
    ...LOOKUP_EXTRAS_FUNCTIONS,
  ],
);
