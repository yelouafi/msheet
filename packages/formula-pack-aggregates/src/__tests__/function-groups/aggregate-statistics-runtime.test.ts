import { describe, it } from "vitest";
import {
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
  "0,4": 1,
  "1,4": 3,
  "2,4": 5,
  "0,5": 1,
  "1,5": 3,
  "2,5": 5,
  "0,10": 5,
  "1,10": 4,
  "2,10": 2,
  "3,10": 2,
  "4,10": 1,
  "0,11": 2,
  "1,11": 2,
  "0,12": 0,
  "1,12": 1,
};

describe("aggregate-owned statistics runtime regression coverage", () => {
  runCases([
    ["lifts LARGE selectors while keeping data ranges aggregate", {
      formula: "=LARGE(A1:A5,E1:E3)",
      cells: selectorCells,
      expected: matrix([[5], [3], [1]]),
    }],
    ["lifts SMALL selectors while keeping data ranges aggregate", {
      formula: "=SMALL(A1:A5,F1:F3)",
      cells: selectorCells,
      expected: matrix([[1], [3], [5]]),
    }],
    ["lifts RANK.EQ order selectors while keeping data ranges aggregate", {
      formula: "=RANK.EQ(L1:L2,K1:K5,M1:M2)",
      cells: selectorCells,
      expected: matrix([[3], [2]]),
    }],
    ["lifts RANK.AVG order selectors while keeping data ranges aggregate", {
      formula: "=RANK.AVG(L1:L2,K1:K5,M1:M2)",
      cells: selectorCells,
      expected: matrix([[3.5], [2.5]]),
    }],
  ]);
});
