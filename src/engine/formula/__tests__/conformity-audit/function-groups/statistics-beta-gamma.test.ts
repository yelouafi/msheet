import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 35 statistics beta / gamma", () => {
  runCases([
    // ---- GAMMA ----
    [
      "GAMMA(2.5) returns Γ(2.5) ≈ 1.3293403882",
      { formula: "=GAMMA(2.5)", expected: approx(1.3293403882, 10) },
    ],
    [
      "GAMMA(5) returns 4! = 24",
      { formula: "=GAMMA(5)", expected: approx(24, 6) },
    ],
    [
      "GAMMA(0.5) returns sqrt(pi)",
      { formula: "=GAMMA(0.5)", expected: approx(1.7724538509, 10) },
    ],
    [
      "GAMMA(0) is a pole -> #NUM!",
      { formula: "=GAMMA(0)", expected: err(ErrorType.NUM) },
    ],
    [
      "GAMMA(-3) rejects negative integer with #NUM!",
      { formula: "=GAMMA(-3)", expected: err(ErrorType.NUM) },
    ],

    // ---- GAMMA.DIST ----
    [
      "GAMMA.DIST cumulative MS example",
      {
        formula: "=GAMMA.DIST(10.00001131, 9, 2, TRUE)",
        expected: approx(0.068094, 6),
      },
    ],
    [
      "GAMMA.DIST density MS example",
      {
        formula: "=GAMMA.DIST(10.00001131, 9, 2, FALSE)",
        expected: approx(0.032639, 6),
      },
    ],
    [
      "GAMMA.DIST rejects x < 0 with #NUM!",
      {
        formula: "=GAMMA.DIST(-1, 2, 1, TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "GAMMA.DIST rejects alpha <= 0 with #NUM!",
      {
        formula: "=GAMMA.DIST(1, 0, 1, TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "GAMMA.DIST rejects beta <= 0 with #NUM!",
      {
        formula: "=GAMMA.DIST(1, 2, 0, TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],

    // ---- GAMMA.INV / round-trip ----
    [
      "GAMMA.INV round-trips the GAMMA.DIST cumulative example",
      {
        formula: "=GAMMA.INV(GAMMA.DIST(10.00001131, 9, 2, TRUE), 9, 2)",
        expected: approx(10.00001131, 6),
      },
    ],
    [
      "GAMMA.INV rejects probability >= 1 with #NUM!",
      {
        formula: "=GAMMA.INV(1, 2, 3)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "GAMMA.INV rejects alpha <= 0 with #NUM!",
      {
        formula: "=GAMMA.INV(0.5, 0, 1)",
        expected: err(ErrorType.NUM),
      },
    ],

    // ---- GAMMADIST / GAMMAINV (legacy aliases) ----
    [
      "GAMMADIST matches GAMMA.DIST (CDF)",
      {
        formula: "=GAMMADIST(10.00001131, 9, 2, TRUE)",
        expected: approx(0.068094, 6),
      },
    ],
    [
      "GAMMADIST rejects x < 0 with #NUM!",
      {
        formula: "=GAMMADIST(-1, 2, 1, FALSE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "GAMMAINV round-trips GAMMADIST",
      {
        formula: "=GAMMAINV(GAMMADIST(5, 3, 2, TRUE), 3, 2)",
        expected: approx(5, 6),
      },
    ],

    // ---- BETA.DIST ----
    [
      "BETA.DIST cumulative MS example on [1,3]",
      {
        formula: "=BETA.DIST(2, 8, 10, TRUE, 1, 3)",
        expected: approx(0.6854706, 7),
      },
    ],
    [
      "BETA.DIST density MS example on [1,3]",
      {
        formula: "=BETA.DIST(2, 8, 10, FALSE, 1, 3)",
        expected: approx(1.4837646, 7),
      },
    ],
    [
      "BETA.DIST defaults A=0, B=1",
      {
        formula: "=BETA.DIST(0.5, 2, 2, TRUE)",
        expected: approx(0.5, 6),
      },
    ],
    [
      "BETA.DIST rejects alpha <= 0 with #NUM!",
      {
        formula: "=BETA.DIST(0.5, 0, 2, TRUE)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BETA.DIST rejects x > B with #NUM!",
      {
        formula: "=BETA.DIST(4, 2, 3, TRUE, 1, 3)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BETA.DIST rejects A >= B with #NUM!",
      {
        formula: "=BETA.DIST(0.5, 2, 2, TRUE, 1, 1)",
        expected: err(ErrorType.NUM),
      },
    ],

    // ---- BETA.INV ----
    [
      "BETA.INV round-trips BETA.DIST MS example",
      {
        formula: "=BETA.INV(0.6854706, 8, 10, 1, 3)",
        expected: approx(2, 5),
      },
    ],
    [
      "BETA.INV(0.5, 1, 1) returns uniform median 0.5",
      {
        formula: "=BETA.INV(0.5, 1, 1)",
        expected: approx(0.5, 6),
      },
    ],
    [
      "BETA.INV rejects probability <= 0 with #NUM!",
      {
        formula: "=BETA.INV(0, 2, 3)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BETA.INV rejects probability > 1 with #NUM!",
      {
        formula: "=BETA.INV(1.5, 2, 3)",
        expected: err(ErrorType.NUM),
      },
    ],

    // ---- BETADIST / BETAINV (legacy) ----
    [
      "BETADIST matches BETA.DIST cumulative MS example",
      {
        formula: "=BETADIST(2, 8, 10, 1, 3)",
        expected: approx(0.6854706, 7),
      },
    ],
    [
      "BETADIST rejects alpha < 0 with #NUM!",
      {
        formula: "=BETADIST(0.5, -1, 2)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BETAINV round-trips BETADIST MS example",
      {
        formula: "=BETAINV(0.6854706, 8, 10, 1, 3)",
        expected: approx(2, 5),
      },
    ],
    [
      "BETAINV rejects probability > 1 with #NUM!",
      {
        formula: "=BETAINV(1.5, 2, 3)",
        expected: err(ErrorType.NUM),
      },
    ],
  ]);
});
