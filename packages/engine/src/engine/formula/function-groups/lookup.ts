import { FORMULA_FUNCTION_PACK as ARRAY_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-array";
import { FORMULA_FUNCTION_PACK as LOOKUP_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-lookup";
import { FORMULA_FUNCTION_PACK as REFERENCE_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-reference";
import type { FormulaFunctionDefinition } from "../function-definition";

const ARRAY_FUNCTIONS = ARRAY_FORMULA_FUNCTION_PACK.functions ?? [];
const PACK_LOOKUP_FUNCTIONS = LOOKUP_FORMULA_FUNCTION_PACK.functions ?? [];
const REFERENCE_FUNCTIONS = (REFERENCE_FORMULA_FUNCTION_PACK.functions ?? []).filter(
  (definition) => definition.category === "reference",
);

export const LOOKUP_FUNCTIONS = [
  ...REFERENCE_FUNCTIONS,
  ...ARRAY_FUNCTIONS,
  ...PACK_LOOKUP_FUNCTIONS,
] as readonly FormulaFunctionDefinition[];
