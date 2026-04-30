import { describe, it } from "vitest";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

const flattenGrid = [
  [1, null],
  [2, 3],
];

const frequencyGrid = [
  [79, 70],
  [85, 79],
  [78, 89],
  [85, null],
  [50, null],
  [81, null],
];

describe("conformity audit: batch 21 array light spill and reducers (planned / TDD north star)", () => {
  runCases([
    [
      "ARRAY_CONSTRAIN returns the top-left rows by columns subarray",
      {
        formula: "=ARRAY_CONSTRAIN({1,2,3;4,5,6;7,8,9},2,2)",
        conformityTarget: "google-baseline",
        expected: matrix([
          [1, 2],
          [4, 5],
        ]),
      },
    ],
    [
      "ARRAY_CONSTRAIN rejects non-positive row counts",
      {
        formula: "=ARRAY_CONSTRAIN({1,2,3},0,1)",
        conformityTarget: "google-baseline",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "FLATTEN returns a single column in row-major order",
      {
        formula: "=FLATTEN({1,2;3,4})",
        conformityTarget: "google-baseline",
        expected: matrix([[1], [2], [3], [4]]),
      },
    ],
    [
      "FLATTEN preserves empty cells instead of skipping them",
      {
        formula: "=FLATTEN(A1:B2)",
        conformityTarget: "google-baseline",
        grid: flattenGrid,
        expected: matrix([[1], [null], [2], [3]]),
      },
    ],
    [
      "FREQUENCY returns a vertical array whose length is bins plus one",
      {
        formula: "=FREQUENCY(A1:A6,B1:B3)",
        grid: frequencyGrid,
        expected: matrix([[1], [2], [3], [0]]),
      },
    ],
    [
      "SUMX2MY2 returns the sum of x squared minus y squared",
      {
        formula: "=SUMX2MY2({1,2},{3,4})",
        expected: -20,
      },
    ],
    [
      "SUMX2PY2 returns the sum of x squared plus y squared",
      {
        formula: "=SUMX2PY2({1,2},{3,4})",
        expected: 30,
      },
    ],
    [
      "SUMXMY2 returns the sum of squared pairwise differences",
      {
        formula: "=SUMXMY2({1,2},{3,4})",
        expected: 8,
      },
    ],
    [
      "SUMXMY2 returns #N/A when the arrays have different sizes",
      {
        formula: "=SUMXMY2({1,2},{1,2,3})",
        expected: err(ErrorType.NA),
      },
    ],
  ]);
});
