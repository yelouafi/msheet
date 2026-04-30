import { describe, it } from "vitest";
import {
  ErrorType,
  approx,
  err,
  matrix,
  runAuditCase,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("engineering CONVERT runtime regression coverage", () => {
  runCases([
    ["lifts CONVERT over arrays and preserves per-cell unit validation", {
      formula: "=CONVERT(A1:A4,B1:B4,C1:C4)",
      cells: {
        "0,0": 1,
        "1,0": 68,
        "2,0": 1,
        "3,0": 1,
        "0,1": "km",
        "1,1": "F",
        "2,1": "bogus",
        "3,1": 1,
        "0,2": "m",
        "1,2": "C",
        "2,2": "m",
        "3,2": "m",
      },
      expected: matrix([[1000], [approx(20, 12)], [err(ErrorType.NA)], [err(ErrorType.VALUE)]]),
    }],
    ["returns #VALUE! for mismatched lifted CONVERT shapes", {
      formula: "=CONVERT(A1:A3,B1:B2,C1:C3)",
      cells: {
        "0,0": 1,
        "1,0": 68,
        "2,0": 1,
        "0,1": "km",
        "1,1": "F",
        "0,2": "m",
        "1,2": "C",
        "2,2": "m",
      },
      expected: err(ErrorType.VALUE),
    }],
  ]);
});
