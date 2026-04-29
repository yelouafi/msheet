import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 22 engineering convert (planned / TDD north star)", () => {
  runCases([
    [
      "CONVERT handles affine temperature conversion from Fahrenheit to Celsius",
      {
        formula: '=CONVERT(68,"F","C")',
        expected: 20,
      },
    ],
    [
      "CONVERT handles weight and mass conversion from pounds to kilograms",
      {
        formula: '=CONVERT(1,"lbm","kg")',
        expected: approx(0.45359237, 8),
      },
    ],
    [
      "CONVERT handles metric prefixes on compatible units",
      {
        formula: '=CONVERT(1,"km","m")',
        expected: 1000,
      },
    ],
    [
      "CONVERT supports the documented stone unit in weight and mass conversions",
      {
        formula: '=CONVERT(1,"stone","lbm")',
        expected: 14,
      },
    ],
    [
      "CONVERT supports the documented U.S. short hundredweight unit",
      {
        formula: '=CONVERT(1,"cwt","lbm")',
        expected: 100,
      },
    ],
    [
      "CONVERT returns #N/A for cross-category conversions",
      {
        formula: '=CONVERT(1,"ft","sec")',
        expected: err(ErrorType.NA),
      },
    ],
    [
      "CONVERT returns #N/A for unknown unit codes",
      {
        formula: '=CONVERT(1,"bogus","m")',
        expected: err(ErrorType.NA),
      },
    ],
    [
      "CONVERT supports the documented Picapt (1/72 in.) alias",
      {
        formula: '=CONVERT(72,"Picapt","in")',
        expected: approx(1, 9),
      },
    ],
    [
      "CONVERT supports the documented pica (1/6 in.) unit",
      {
        formula: '=CONVERT(6,"pica","in")',
        expected: approx(1, 9),
      },
    ],
    [
      "CONVERT rejects a nontext unit argument with #VALUE!",
      {
        formula: '=CONVERT(1,1,"m")',
        expected: err(ErrorType.VALUE),
      },
    ],
  ]);
});
