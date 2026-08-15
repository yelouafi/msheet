import { FORMULA_FUNCTION_PACK } from "../index";
import { createFormulaPackAuditRunner } from "@msheet/formula/test-utils/conformity";

export * from "@msheet/formula/test-utils/conformity";

export const runAuditCase = createFormulaPackAuditRunner([
  FORMULA_FUNCTION_PACK,
]);
