import { describe, it } from "vitest";
import { ErrorType } from "../../../core/errors";
import {
  err,
  runAuditCase,
  type AuditFormulaCase,
} from "../conformity-audit/harness";

type NamedDebtCase = [description: string, spec: AuditFormulaCase];

function runDebtCases(cases: NamedDebtCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => {
      runAuditCase(spec);
    });
  });
}

describe("formula parity debt", () => {
  describe("batch 4 text gaps", () => {
    runDebtCases([
      [
        "ARABIC should reject invalid subtractive numerals",
        {
          formula: '=ARABIC("IM")',
          expected: err(ErrorType.VALUE),
        },
      ],
    ]);
  });
});
