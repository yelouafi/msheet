import { describe, it } from "vitest";
import { ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedDebtCase = [description: string, spec: AuditFormulaCase];

function runDebtCases(cases: NamedDebtCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => {
      runAuditCase(spec);
    });
  });
}

describe("formula parity debt: text pack", () => {
  describe("ARABIC", () => {
    runDebtCases([
      [
        "should reject invalid subtractive numerals",
        {
          formula: '=ARABIC("IM")',
          expected: err(ErrorType.VALUE),
        },
      ],
    ]);
  });
});
