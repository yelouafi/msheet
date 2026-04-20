import { describe, it } from "vitest";
import { ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 24 matrix algebra (planned / TDD north star)", () => {
  runCases([
    [
      "MMULT returns the matrix product",
      {
        formula: "=MMULT({1,2;3,4},{5,6;7,8})",
        expected: matrix([
          [19, 22],
          [43, 50],
        ]),
      },
    ],
    [
      "MMULT rejects incompatible inner dimensions",
      {
        formula: "=MMULT({1,2;3,4},{1,2,3})",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "MDETERM returns the determinant of a square matrix",
      {
        formula: "=MDETERM({1,2;3,4})",
        expected: -2,
      },
    ],
    [
      "MDETERM rejects non-square matrices",
      {
        formula: "=MDETERM({1,2,3;4,5,6})",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "MINVERSE returns the inverse of a nonsingular matrix",
      {
        formula: "=MINVERSE({4,7;2,6})",
        expected: matrix([
          [0.6, -0.7],
          [-0.2, 0.4],
        ]),
      },
    ],
    [
      "MINVERSE returns #NUM! for singular matrices",
      {
        formula: "=MINVERSE({1,2;2,4})",
        expected: err(ErrorType.NUM),
      },
    ],
  ]);
});
