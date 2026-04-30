import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-formatting";
import type { FormulaFunctionDefinition } from "../function-definition";

export const FORMATTING_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
