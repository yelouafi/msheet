import { describe, it } from "vitest";
import { runAuditCase, type AuditFormulaCase } from "../conformity-audit/harness";

type NamedKnownFailureCase = [description: string, spec: AuditFormulaCase];

function runKnownFailures(cases: NamedKnownFailureCase[]) {
  cases.forEach(([description, spec]) => {
    it.fails(description, () => {
      runAuditCase(spec);
    });
  });
}

describe("known Excel parity failures", () => {
  describe("CHOOSE array selector", () => {
    runKnownFailures([
      [
        "should broadcast an array-valued index_num",
        {
          formula: '=COLUMNS(CHOOSE({1,2},"a","b"))',
          expected: 2,
        },
      ],
    ]);
  });
});
