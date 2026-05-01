import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 25 financial depreciation (planned / TDD north star)", () => {
  runCases([
    [
      "DB returns the documented first-period partial-year depreciation",
      {
        formula: "=DB(1000000,100000,6,1,7)",
        expected: approx(186083.33, 2),
      },
    ],
    [
      "DB rejects periods beyond the documented valid range",
      {
        formula: "=DB(1000,100,5,6,12)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "DDB returns the documented first daily depreciation amount",
      {
        formula: "=DDB(2400,300,3650,1)",
        expected: approx(1.32, 2),
      },
    ],
    [
      "DDB returns the documented final-period depreciation amount",
      {
        formula: "=DDB(2400,300,10,10)",
        expected: approx(22.12, 2),
      },
    ],
    [
      "VDB matches the documented one-period depreciation example",
      {
        formula: "=VDB(2400,300,3650,0,1)",
        expected: approx(1.32, 2),
      },
    ],
    [
      "VDB supports fractional end periods and custom factors",
      {
        formula: "=VDB(2400,300,10,0,0.875,1.5)",
        expected: approx(315, 2),
      },
    ],
    [
      "VDB respects the no_switch mode for declining-balance-only depreciation",
      {
        formula: "=VDB(2400,300,10,6,10,2,TRUE)",
        expected: approx(329.15, 2),
      },
    ],
    [
      "VDB allows default factor before no_switch",
      {
        formula: "=VDB(2400,300,10,6,10,,TRUE)",
        expected: approx(329.15, 2),
      },
    ],
    [
      "VDB treats omitted no_switch as FALSE",
      {
        formula: "=VDB(2400,300,10,6,10,2,)",
        expected: approx(329.15, 2),
      },
    ],
  ]);
});
