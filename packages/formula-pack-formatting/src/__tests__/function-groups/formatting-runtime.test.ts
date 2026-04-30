import { describe, it } from "vitest";
import {
  ErrorType,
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

describe("formatting runtime regression coverage", () => {
  runCases([
    ["lifts TEXT over arrays and preserves per-cell errors", {
      formula: "=TEXT(A1:A3,B1:B3)",
      cells: {
        "0,0": 1234.567,
        "1,0": -89.5,
        "2,0": "oops",
        "0,1": "0.0",
        "1,1": "0.00",
        "2,1": "0",
      },
      expected: matrix([["1234.6"], ["-89.50"], [err(ErrorType.VALUE)]]),
    }],
    ["lifts DOLLAR over arrays and preserves per-cell errors", {
      formula: "=DOLLAR(A1:A3,B1:B3)",
      cells: {
        "0,0": 1234.567,
        "1,0": -89.5,
        "2,0": "oops",
        "0,1": 1,
        "1,1": 0,
        "2,1": 2,
      },
      expected: matrix([["$1,234.6"], ["($90)"], [err(ErrorType.VALUE)]]),
    }],
    ["lifts FIXED over arrays and preserves per-cell errors", {
      formula: "=FIXED(A1:A3,B1:B3,C1:C3)",
      cells: {
        "0,0": 1234.567,
        "1,0": -89.5,
        "2,0": "oops",
        "0,1": 1,
        "1,1": 0,
        "2,1": 2,
        "0,2": false,
        "1,2": true,
        "2,2": false,
      },
      expected: matrix([["1,234.6"], ["-90"], [err(ErrorType.VALUE)]]),
    }],
    ["fills omitted FIXED defaults when lifting over arrays", {
      formula: "=FIXED(A1:A3)",
      cells: {
        "0,0": 1234.567,
        "1,0": -89.5,
        "2,0": "oops",
      },
      expected: matrix([["1,234.57"], ["-89.50"], [err(ErrorType.VALUE)]]),
    }],
    ["returns #VALUE! for mismatched lifted TEXT shapes", {
      formula: "=TEXT(A1:A2,B1:B3)",
      cells: {
        "0,0": 1234.567,
        "1,0": -89.5,
        "0,1": "0.0",
        "1,1": "0.00",
        "2,1": "0",
      },
      expected: err(ErrorType.VALUE),
    }],
    ["returns #VALUE! for mismatched lifted FIXED shapes", {
      formula: "=FIXED(A1:A2,B1:B2,C1:C3)",
      cells: {
        "0,0": 1234.567,
        "1,0": -89.5,
        "0,1": 1,
        "1,1": 0,
        "0,2": false,
        "1,2": true,
        "2,2": false,
      },
      expected: err(ErrorType.VALUE),
    }],
  ]);
});
