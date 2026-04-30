import {
  runAuditCase as runFormulaAuditCase,
  type AuditFormulaCase,
} from "@msheet/formula/test-utils/conformity";
import { resolveFormulaFunctionRegistry } from "../../function-registry";

export * from "@msheet/formula/test-utils/conformity";

export function runAuditCase(caseSpec: AuditFormulaCase) {
  runFormulaAuditCase(caseSpec, {
    registry: resolveFormulaFunctionRegistry(),
  });
}
