import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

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
      "PV allows default fv before payment type",
      {
        formula: "=PV(0.1,1,-110,,1)",
        expected: approx(110, 9),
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
      "FV allows default pv before payment type",
      {
        formula: "=FV(0.1,1,-100,,1)",
        expected: approx(110, 9),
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
      "PMT allows default fv before payment type",
      {
        formula: "=PMT(0.1,1,110,,1)",
        expected: approx(-110, 9),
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
      "NPER allows default fv before payment type",
      {
        formula: "=NPER(0.1,-110,110,,1)",
        expected: approx(1, 9),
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
      "SYD rejects periods beyond the asset life",
      {
        formula: "=SYD(10000,1000,5,6)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "SYD rejects a non-positive asset life",
      {
        formula: "=SYD(10000,1000,0,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "SYD rejects periods between zero and one",
      {
        formula: "=SYD(10000,1000,5,0.5)",
        expected: err(ErrorType.NUM),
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
      "DOLLARDE returns divide-by-zero when fraction truncates to zero",
      {
        formula: "=DOLLARDE(1.02,0.5)",
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "DOLLARFR converts a decimal dollar to fractional form",
      {
        formula: "=DOLLARFR(1.125,16)",
        expected: 1.02,
      },
    ],
    [
      "DOLLARFR returns divide-by-zero when fraction truncates to zero",
      {
        formula: "=DOLLARFR(1.5,0.5)",
        expected: err(ErrorType.DIV0),
      },
    ],
  ]);
});
