import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-reference";
import type { FormulaFunctionDefinition } from "../function-definition";

const REFERENCE_EXTRA_FUNCTION_IDS = new Set(["lookup", "formulatext"]);

export const LOOKUP_EXTRAS_FUNCTIONS = (FORMULA_FUNCTION_PACK.functions ?? []).filter(
  (definition) => REFERENCE_EXTRA_FUNCTION_IDS.has(definition.id),
) as readonly FormulaFunctionDefinition[];
