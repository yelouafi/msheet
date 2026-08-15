import { FORMULA_FUNCTION_PACK } from "../index";
import { createFormulaPackAuditRunner } from "@msheet/formula/test-utils/conformity";
import { FORMULA_FUNCTION_PACK as DATE_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-date";
import { FORMULA_FUNCTION_PACK as INFORMATION_FORMULA_FUNCTION_PACK } from "@msheet/formula-pack-information";

export * from "@msheet/formula/test-utils/conformity";

export const runAuditCase = createFormulaPackAuditRunner([
  FORMULA_FUNCTION_PACK,
  DATE_FORMULA_FUNCTION_PACK,
  INFORMATION_FORMULA_FUNCTION_PACK,
]);
