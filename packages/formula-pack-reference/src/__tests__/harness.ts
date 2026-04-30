import { FORMULA_FUNCTION_PACK } from "../index";
import { createFormulaPackAuditRunner } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK as AGGREGATES_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-aggregates";
import { FORMULA_FUNCTION_PACK as ARRAY_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-array";

export * from "@msheet/formula/test-utils/conformity";

export const runAuditCase = createFormulaPackAuditRunner([
  FORMULA_FUNCTION_PACK,
  AGGREGATES_FORMULA_FUNCTION_PACK,
  ARRAY_FORMULA_FUNCTION_PACK,
]);
