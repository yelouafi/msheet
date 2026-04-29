import { describe, it } from "vitest";
import {
  approx,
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

describe("conformity audit: batch 33 statistics easy", () => {
  runCases([
    // -------------------------------------------------------------------
    // FISHER
    // -------------------------------------------------------------------
    [
      "FISHER returns the Fisher transformation at 0.75 (MS example)",
      {
        formula: "=FISHER(0.75)",
        expected: approx(0.9729551, 7),
      },
    ],
    [
      "FISHER(0) is zero",
      {
        formula: "=FISHER(0)",
        expected: approx(0, 9),
      },
    ],
    [
      "FISHER rejects x = 1 boundary with #NUM!",
      {
        formula: "=FISHER(1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "FISHER rejects x = -1 boundary with #NUM!",
      {
        formula: "=FISHER(-1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "FISHER rejects x outside (-1, 1) with #NUM!",
      {
        formula: "=FISHER(1.5)",
        expected: err(ErrorType.NUM),
      },
    ],

    // -------------------------------------------------------------------
    // FISHERINV
    // -------------------------------------------------------------------
    [
      "FISHERINV returns ≈ 0.75 for 0.972955 (MS example)",
      {
        formula: "=FISHERINV(0.972955)",
        expected: approx(0.75, 5),
      },
    ],
    [
      "FISHERINV(0) is zero",
      {
        formula: "=FISHERINV(0)",
        expected: approx(0, 9),
      },
    ],
    [
      "FISHERINV round-trips FISHER(0.5)",
      {
        formula: "=FISHERINV(FISHER(0.5))",
        expected: approx(0.5, 9),
      },
    ],
    [
      "FISHERINV rejects non-numeric text with #VALUE!",
      {
        formula: "=FISHERINV(\"abc\")",
        expected: err(ErrorType.VALUE),
      },
    ],

    // -------------------------------------------------------------------
    // MODE.MULT
    // -------------------------------------------------------------------
    [
      "MODE.MULT spills three-way tie vertically in first-seen order",
      {
        formula: "=MODE.MULT(1,2,3,4,3,2,1,2,3,5,6,1)",
        expected: matrix([[1], [2], [3]]),
      },
    ],
    [
      "MODE.MULT returns a single-element spill for a unique mode",
      {
        formula: "=MODE.MULT(5.6, 4, 4, 3, 2, 4)",
        expected: matrix([[4]]),
      },
    ],
    [
      "MODE.MULT returns #N/A when every value appears once",
      {
        formula: "=MODE.MULT(1, 2, 3)",
        expected: err(ErrorType.NA),
      },
    ],

    // -------------------------------------------------------------------
    // CONFIDENCE.NORM / CONFIDENCE
    // -------------------------------------------------------------------
    [
      "CONFIDENCE.NORM returns ≈ 0.692952 for MS example",
      {
        formula: "=CONFIDENCE.NORM(0.05, 2.5, 50)",
        expected: approx(0.692952, 6),
      },
    ],
    [
      "CONFIDENCE.NORM rejects alpha <= 0 with #NUM!",
      {
        formula: "=CONFIDENCE.NORM(0, 2.5, 50)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE.NORM rejects alpha >= 1 with #NUM!",
      {
        formula: "=CONFIDENCE.NORM(1, 2.5, 50)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE.NORM rejects standard_dev <= 0 with #NUM!",
      {
        formula: "=CONFIDENCE.NORM(0.05, -1, 50)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE.NORM rejects size < 1 with #NUM!",
      {
        formula: "=CONFIDENCE.NORM(0.05, 2.5, 0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE (legacy alias) mirrors CONFIDENCE.NORM for MS example",
      {
        formula: "=CONFIDENCE(0.05, 2.5, 50)",
        expected: approx(0.692952, 6),
      },
    ],
    [
      "CONFIDENCE.T returns ≈ 0.284196855 for the MS example",
      {
        formula: "=CONFIDENCE.T(0.05, 1, 50)",
        expected: approx(0.284196855, 9),
      },
    ],
    [
      "CONFIDENCE.T truncates a non-integer sample size before computing",
      {
        formula: "=CONFIDENCE.T(0.05, 1, 50.9)",
        expected: approx(0.284196855, 9),
      },
    ],
    [
      "CONFIDENCE.T rejects alpha <= 0 with #NUM!",
      {
        formula: "=CONFIDENCE.T(0, 1, 50)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE.T rejects alpha >= 1 with #NUM!",
      {
        formula: "=CONFIDENCE.T(1, 1, 50)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE.T rejects standard_dev <= 0 with #NUM!",
      {
        formula: "=CONFIDENCE.T(0.05, 0, 50)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE.T rejects size < 1 with #NUM!",
      {
        formula: "=CONFIDENCE.T(0.05, 1, 0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "CONFIDENCE.T returns #DIV/0! when the truncated sample size is 1",
      {
        formula: "=CONFIDENCE.T(0.05, 1, 1.9)",
        expected: err(ErrorType.DIV0),
      },
    ],

    // -------------------------------------------------------------------
    // Z.TEST / ZTEST
    // -------------------------------------------------------------------
    [
      "Z.TEST returns ≈ 0.090574 for the MS sample with sigma omitted",
      {
        formula: "=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4)",
        expected: approx(0.090574, 6),
      },
    ],
    [
      "Z.TEST returns > 0.5 when the sample mean is below the hypothesized value",
      {
        formula: "=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 6)",
        expected: approx(0.863043, 6),
      },
    ],
    [
      "Z.TEST honors an explicit sigma argument",
      {
        formula: "=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4, 2.5)",
        expected: approx(0.082052, 6),
      },
    ],
    [
      "Z.TEST returns #DIV/0! when sigma is explicitly zero",
      {
        formula: "=Z.TEST({3,6,7,8,6,5,4,2,1,9}, 4, 0)",
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "Z.TEST returns #DIV/0! when sample stdev is zero and sigma is omitted",
      {
        formula: "=Z.TEST({5,5,5,5,5}, 4)",
        expected: err(ErrorType.DIV0),
      },
    ],
    [
      "ZTEST (legacy alias) matches Z.TEST for the MS sample",
      {
        formula: "=ZTEST({3,6,7,8,6,5,4,2,1,9}, 4)",
        expected: approx(0.090574, 6),
      },
    ],
  ]);
});
