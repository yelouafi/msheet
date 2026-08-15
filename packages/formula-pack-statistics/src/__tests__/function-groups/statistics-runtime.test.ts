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

const selectorCells = {
  "0,0": 1,
  "1,0": 2,
  "2,0": 3,
  "3,0": 4,
  "4,0": 5,
  "0,1": 0.25,
  "1,1": 0.5,
  "2,1": 0.75,
  "0,2": 1,
  "1,2": 3,
  "2,2": 5,
  "0,3": 0,
  "1,3": 2,
  "2,3": 4,
  "0,4": 1,
  "1,4": 3,
  "2,4": 5,
  "0,5": 1,
  "1,5": 3,
  "2,5": 5,
  "0,6": 1,
  "1,6": 3,
  "2,6": 5,
  "0,7": 3,
  "1,7": 3,
  "2,7": 3,
  "0,8": 2,
  "1,8": 0,
  "2,8": 1,
  "0,9": 0.2,
  "1,9": 0.4,
  "2,9": 1,
  "0,10": 5,
  "1,10": 4,
  "2,10": 2,
  "3,10": 2,
  "4,10": 1,
  "0,11": 2,
  "1,11": 2,
  "0,12": 0,
  "1,12": 1,
  "0,13": 0.2,
  "1,13": "oops",
  "2,13": 0.4,
};

describe("statistics runtime regression coverage", () => {
  runCases([
    ["lifts PERCENTILE.INC selectors while keeping data ranges aggregate", {
      formula: "=PERCENTILE.INC(A1:A5,B1:B3)",
      cells: selectorCells,
      expected: matrix([[2], [3], [4]]),
    }],
    ["lifts PERCENTILE.EXC selectors while keeping data ranges aggregate", {
      formula: "=PERCENTILE.EXC(A1:A5,B1:B3)",
      cells: selectorCells,
      expected: matrix([[1.5], [3], [4.5]]),
    }],
    ["lifts PERCENTRANK.INC selectors while keeping data ranges aggregate", {
      formula: "=PERCENTRANK.INC(A1:A5,C1:C3)",
      cells: selectorCells,
      expected: matrix([[0], [0.5], [1]]),
    }],
    ["lifts QUARTILE.INC selectors while keeping data ranges aggregate", {
      formula: "=QUARTILE.INC(A1:A5,D1:D3)",
      cells: selectorCells,
      expected: matrix([[1], [3], [5]]),
    }],
    ["lifts STANDARDIZE over arrays with per-cell domain errors", {
      formula: "=STANDARDIZE(G1:G3,H1:H3,I1:I3)",
      cells: selectorCells,
      expected: matrix([[-1], [err(ErrorType.NUM)], [2]]),
    }],
    ["lifts TRIMMEAN percentage selectors with per-cell domain errors", {
      formula: "=TRIMMEAN(A1:A5,J1:J3)",
      cells: selectorCells,
      expected: matrix([[3], [3], [err(ErrorType.NUM)]]),
    }],
    ["lifts TRIMMEAN percentages with per-cell coercion errors", {
      formula: "=TRIMMEAN(A1:A5,N1:N3)",
      cells: selectorCells,
      expected: matrix([[3], [err(ErrorType.VALUE)], [3]]),
    }],
    ["returns #VALUE! for mismatched lifted STANDARDIZE shapes", {
      formula: "=STANDARDIZE(A1:A3,B1:B2,1)",
      cells: { "0,0": 1, "1,0": 2, "2,0": 3, "0,1": 1, "1,1": 2 },
      expected: err(ErrorType.VALUE),
    }],
  ]);
});
