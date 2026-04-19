import { describe, it } from "vitest";
import { approx, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 15 statistics descriptive (planned / TDD north star)", () => {
  describe("A-variants", () => {
    runCases([
      [
        "VARA coerces booleans and text the Excel way",
        {
          formula: "=VARA(A1:A3)",
          grid: [[1], [true], ["text"]],
          expected: approx(0.333333333, 9),
        },
      ],
      [
        "VARPA coerces booleans and text the Excel way",
        {
          formula: "=VARPA(A1:A3)",
          grid: [[1], [true], ["text"]],
          expected: approx(0.222222222, 9),
        },
      ],
      [
        "STDEVA coerces booleans and text the Excel way",
        {
          formula: "=STDEVA(A1:A3)",
          grid: [[1], [true], ["text"]],
          expected: approx(0.577350269, 9),
        },
      ],
      [
        "STDEVPA coerces booleans and text the Excel way",
        {
          formula: "=STDEVPA(A1:A3)",
          grid: [[1], [true], ["text"]],
          expected: approx(0.471404521, 9),
        },
      ],
    ]);
  });

  describe("descriptive reducers", () => {
    runCases([
      [
        "AVEDEV returns the mean absolute deviation",
        {
          formula: "=AVEDEV(A1:A8)",
          grid: [[2], [4], [4], [4], [5], [5], [7], [9]],
          expected: 1.5,
        },
      ],
      [
        "DEVSQ returns the sum of squared deviations from the mean",
        {
          formula: "=DEVSQ(A1:A8)",
          grid: [[2], [4], [4], [4], [5], [5], [7], [9]],
          expected: 32,
        },
      ],
      [
        "GEOMEAN returns the geometric mean",
        {
          formula: "=GEOMEAN(A1:A3)",
          grid: [[4], [1], [0.03125]],
          expected: 0.5,
        },
      ],
      [
        "HARMEAN returns the harmonic mean",
        {
          formula: "=HARMEAN(A1:A3)",
          grid: [[1], [2], [4]],
          expected: approx(1.714285714, 9),
        },
      ],
      [
        "STANDARDIZE returns the z-score",
        {
          formula: "=STANDARDIZE(42,40,1.5)",
          expected: approx(1.333333333, 9),
        },
      ],
      [
        "SKEW returns sample skewness",
        {
          formula: "=SKEW(A1:A10)",
          grid: [[3], [4], [5], [2], [3], [4], [5], [6], [4], [7]],
          expected: approx(0.359543071, 9),
        },
      ],
      [
        "SKEW.P returns population skewness",
        {
          formula: "=SKEW.P(A1:A10)",
          grid: [[3], [4], [5], [2], [3], [4], [5], [6], [4], [7]],
          expected: approx(0.303193339, 9),
        },
      ],
      [
        "KURT returns excess kurtosis",
        {
          formula: "=KURT(A1:A10)",
          grid: [[3], [4], [5], [2], [3], [4], [5], [6], [4], [7]],
          expected: approx(-0.151799637, 9),
        },
      ],
      [
        "TRIMMEAN trims equally from both tails",
        {
          formula: "=TRIMMEAN(A1:A8,0.2)",
          grid: [[1], [2], [3], [4], [5], [6], [7], [8]],
          expected: 4.5,
        },
      ],
    ]);
  });
});
