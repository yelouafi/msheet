import { FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-engineering";
import type { FormulaFunctionDefinition } from "../function-definition";

export const ENGINEERING_CONVERT_FUNCTIONS =
  (FORMULA_FUNCTION_PACK.functions ?? []).filter((definition) => (
    definition.id === "convert"
  )) as readonly FormulaFunctionDefinition[];
