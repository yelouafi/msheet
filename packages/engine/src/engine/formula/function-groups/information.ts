import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-information";
import type { FormulaFunctionDefinition } from "../function-definition";

export const INFORMATION_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
