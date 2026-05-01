import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 20 financial TVM follow-ons (planned / TDD north star)", () => {
  runCases([
    [
      "PPMT returns the principal component for the first payment period",
      {
        formula: "=PPMT(0.10/12,1,24,2000)",
        expected: approx(-75.623186008, 9),
      },
    ],
    [
      "PPMT allows default fv before payment type",
      {
        formula: "=PPMT(0.1,1,1,110,,1)",
        expected: approx(-110, 9),
      },
    ],
    [
      "PPMT rejects periods outside the 1..nper range",
      {
        formula: "=PPMT(0.05,0,12,1000)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IPMT returns zero for the first period when payments are at the beginning of the period",
      {
        formula: "=IPMT(0.05,1,10,1000,0,1)",
        expected: 0,
      },
    ],
    [
      "IPMT allows default fv before payment type",
      {
        formula: "=IPMT(0.1,1,1,110,,1)",
        expected: approx(0, 9),
      },
    ],
    [
      "IPMT returns the first-period interest for a standard end-of-period loan",
      {
        formula: "=IPMT(0.10/12,1,36,8000)",
        expected: approx(-66.666666667, 9),
      },
    ],
    [
      "ISPMT returns straight-line interest for a fixed-principal schedule",
      {
        formula: "=ISPMT(0.1,1,10,1000)",
        expected: -90,
      },
    ],
    [
      "ISPMT rejects periods below 1",
      {
        formula: "=ISPMT(0.1,0,3,1000)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "ISPMT rejects periods above nper",
      {
        formula: "=ISPMT(0.1,4,3,1000)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "EFFECT converts a nominal rate and compounding frequency into an effective annual rate",
      {
        formula: "=EFFECT(0.0525,4)",
        expected: approx(0.053542667, 9),
      },
    ],
    [
      "NOMINAL converts an effective annual rate into its nominal equivalent",
      {
        formula: "=NOMINAL(0.05354266737075819,4)",
        expected: approx(0.0525, 9),
      },
    ],
    [
      "PDURATION returns the number of periods needed to grow pv to fv",
      {
        formula: "=PDURATION(0.1,100,121)",
        expected: approx(2, 9),
      },
    ],
    [
      "EFFECT rejects a logical nominal_rate argument with #VALUE!",
      {
        formula: "=EFFECT(TRUE,4)",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "NOMINAL rejects a logical effect_rate argument with #VALUE!",
      {
        formula: "=NOMINAL(TRUE,4)",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "PDURATION rejects a logical rate argument with #VALUE!",
      {
        formula: "=PDURATION(TRUE,100,121)",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "NPV discounts equally spaced cash flows from period 1 forward",
      {
        formula: "=NPV(0.1,110,121)",
        expected: approx(200, 9),
      },
    ],
  ]);
});
