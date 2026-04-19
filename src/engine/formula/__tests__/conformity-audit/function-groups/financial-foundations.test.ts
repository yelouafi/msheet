import { describe, it } from "vitest";
import { approx, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 18 financial foundations (planned / TDD north star)", () => {
  runCases([
    [
      "PV supports the zero-rate branch",
      {
        formula: "=PV(0,10,-100)",
        expected: 1000,
      },
    ],
    [
      "FV supports the zero-rate branch",
      {
        formula: "=FV(0,10,-100)",
        expected: 1000,
      },
    ],
    [
      "PMT supports the zero-rate branch",
      {
        formula: "=PMT(0,10,1000)",
        expected: -100,
      },
    ],
    [
      "NPER supports the zero-rate branch",
      {
        formula: "=NPER(0,-100,1000)",
        expected: 10,
      },
    ],
    [
      "RRI returns the equivalent growth rate per period",
      {
        formula: "=RRI(10,100,200)",
        expected: approx(0.071773463, 9),
      },
    ],
    [
      "FVSCHEDULE compounds through a schedule of rates",
      {
        formula: "=FVSCHEDULE(A1,A2:A3)",
        grid: [[100], [0.1], [0.2]],
        expected: 132,
      },
    ],
    [
      "SLN returns straight-line depreciation",
      {
        formula: "=SLN(30000,7500,10)",
        expected: 2250,
      },
    ],
    [
      "SYD returns sum-of-years' digits depreciation",
      {
        formula: "=SYD(30000,7500,10,1)",
        expected: approx(4090.909091, 9),
      },
    ],
    [
      "DOLLARDE converts a fractional dollar to decimal form",
      {
        formula: "=DOLLARDE(1.02,16)",
        expected: 1.125,
      },
    ],
    [
      "DOLLARFR converts a decimal dollar to fractional form",
      {
        formula: "=DOLLARFR(1.125,16)",
        expected: 1.02,
      },
    ],
  ]);
});
