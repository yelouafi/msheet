import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-aggregates";
import type { FormulaFunctionDefinition } from "../function-definition";

export const AGGREGATE_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []) as readonly FormulaFunctionDefinition[];
