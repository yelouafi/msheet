import { FORMULA_FUNCTION_PACK } from "../index";
import { createFormulaPackAuditRunner } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK as CONVERSION_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-conversion";

export * from "@msheet/formula/test-utils/conformity";

export const runAuditCase = createFormulaPackAuditRunner([
  FORMULA_FUNCTION_PACK,
  CONVERSION_FORMULA_FUNCTION_PACK,
]);
