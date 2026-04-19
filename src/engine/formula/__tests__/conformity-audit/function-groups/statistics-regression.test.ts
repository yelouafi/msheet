import { describe, it } from "vitest";
import { approx, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 14 statistics regression and dispersion (planned / TDD north star)", () => {
  describe("variance and standard deviation", () => {
    runCases([
      [
        "VAR matches sample variance",
        {
          formula: "=VAR(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "VAR.S matches sample variance",
        {
          formula: "=VAR.S(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "VAR.P matches population variance",
        {
          formula: "=VAR.P(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.666666667, 9),
        },
      ],
      [
        "VARP matches population variance",
        {
          formula: "=VARP(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.666666667, 9),
        },
      ],
      [
        "STDEV matches sample standard deviation",
        {
          formula: "=STDEV(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "STDEV.S matches sample standard deviation",
        {
          formula: "=STDEV.S(A1:A3)",
          grid: [[1], [2], [3]],
          expected: 1,
        },
      ],
      [
        "STDEV.P matches population standard deviation",
        {
          formula: "=STDEV.P(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.816496581, 9),
        },
      ],
      [
        "STDEVP matches population standard deviation",
        {
          formula: "=STDEVP(A1:A3)",
          grid: [[1], [2], [3]],
          expected: approx(0.816496581, 9),
        },
      ],
    ]);
  });

  describe("covariance and correlation", () => {
    runCases([
      [
        "COVAR matches population covariance",
        {
          formula: "=COVAR(A1:A3,B1:B3)",
          grid: [
            [1, 2],
            [2, 4],
            [3, 6],
          ],
          expected: approx(1.333333333, 9),
        },
      ],
      [
        "COVARIANCE.P matches population covariance",
        {
          formula: "=COVARIANCE.P(A1:A3,B1:B3)",
          grid: [
            [1, 2],
            [2, 4],
            [3, 6],
          ],
          expected: approx(1.333333333, 9),
        },
      ],
      [
        "COVARIANCE.S matches sample covariance",
        {
          formula: "=COVARIANCE.S(A1:A3,B1:B3)",
          grid: [
            [1, 2],
            [2, 4],
            [3, 6],
          ],
          expected: 2,
        },
      ],
      [
        "CORREL returns the Pearson correlation coefficient",
        {
          formula: "=CORREL(A1:A3,B1:B3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
      [
        "PEARSON returns the Pearson correlation coefficient",
        {
          formula: "=PEARSON(A1:A3,B1:B3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
      [
        "RSQ returns the coefficient of determination",
        {
          formula: "=RSQ(A1:A3,B1:B3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
    ]);
  });

  describe("linear regression", () => {
    runCases([
      [
        "SLOPE returns the regression slope",
        {
          formula: "=SLOPE(B1:B3,A1:A3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 2,
        },
      ],
      [
        "INTERCEPT returns the regression intercept",
        {
          formula: "=INTERCEPT(B1:B3,A1:A3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 1,
        },
      ],
      [
        "STEYX is zero for a perfectly linear relationship",
        {
          formula: "=STEYX(B1:B3,A1:A3)",
          grid: [
            [1, 3],
            [2, 5],
            [3, 7],
          ],
          expected: 0,
        },
      ],
    ]);
  });
});
