import { FORMULA_FUNCTION_PACK } from "../index";
import { createFormulaPackAuditRunner } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK as MATH_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-math";
import { FORMULA_FUNCTION_PACK as REFERENCE_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-reference";

export * from "@msheet/formula/test-utils/conformity";

export const runAuditCase = createFormulaPackAuditRunner([
  FORMULA_FUNCTION_PACK,
  MATH_FORMULA_FUNCTION_PACK,
  REFERENCE_FORMULA_FUNCTION_PACK,
]);
