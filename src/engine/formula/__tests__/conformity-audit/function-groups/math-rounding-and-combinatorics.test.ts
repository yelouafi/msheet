import { describe, it } from "vitest";
import { ErrorType } from "../../../../core/errors";
import { runAuditCase, type AuditFormulaCase } from "../harness";

const numError = { kind: "error" as const, error: ErrorType.NUM };

function inferDigits(source: string) {
  const normalized = source.toLowerCase();
  if (normalized.includes("e")) {
    const [mantissa, exponentText] = normalized.split("e");
    const decimals = (mantissa.split(".")[1] ?? "").length;
    const exponent = Number(exponentText);
    return Math.max(0, decimals - exponent);
  }

  const decimals = (normalized.split(".")[1] ?? "").length;
  return decimals === 0 ? 10 : decimals;
}

function sourceApprox(source: string, digits = inferDigits(source)) {
  return {
    kind: "approx" as const,
    value: Number(source),
    digits,
  };
}

function auditCases(cases: Array<[string, AuditFormulaCase]>) {
  cases.forEach(([description, caseSpec]) => {
    it(description, () => {
      runAuditCase(caseSpec);
    });
  });
}

describe("EVEN - Microsoft Support", () => {
  auditCases([
    ["rounds 1.5 up to the nearest even integer", { formula: "=EVEN(1.5)", expected: 2 }],
    ["rounds 3 up to the nearest even integer", { formula: "=EVEN(3)", expected: 4 }],
    ["keeps 2 at the same even integer", { formula: "=EVEN(2)", expected: 2 }],
    ["rounds -1 away from zero to the nearest even integer", { formula: "=EVEN(-1)", expected: -2 }],
    ["keeps 0 at 0 per MS docs", { formula: "=EVEN(0)", expected: 0 }],
  ]);
});

describe("CEILING - Microsoft Support", () => {
  auditCases([
    ["rounds 2.5 up to the nearest multiple of 1", { formula: "=CEILING(2.5, 1)", expected: 3 }],
    ["rounds -2.5 up to the nearest multiple of -2", { formula: "=CEILING(-2.5, -2)", expected: -4 }],
    ["rounds -2.5 up to the nearest multiple of 2", { formula: "=CEILING(-2.5, 2)", expected: -2 }],
    [
      "keeps 1.5 at the nearest multiple of 0.1",
      { formula: "=CEILING(1.5, 0.1)", expected: sourceApprox("1.5") },
    ],
    [
      "rounds 0.234 up to the nearest multiple of 0.01",
      { formula: "=CEILING(0.234, 0.01)", expected: sourceApprox("0.24") },
    ],
  ]);
});

describe("CEILING.MATH - Microsoft Support", () => {
  auditCases([
    [
      "rounds 24.3 up to the nearest multiple of 5",
      { formula: "=CEILING.MATH(24.3,5)", expected: 25 },
    ],
    ["rounds 6.7 up to the nearest integer", { formula: "=CEILING.MATH(6.7)", expected: 7 }],
    [
      "rounds -8.1 toward zero to the nearest multiple of 2",
      { formula: "=CEILING.MATH(-8.1,2)", expected: -8 },
    ],
    [
      "reverses the negative rounding direction with mode -1",
      { formula: "=CEILING.MATH(-5.5,2,-1)", expected: -6 },
    ],
  ]);
});

describe("CEILING.PRECISE - Microsoft Support", () => {
  auditCases([
    ["rounds 4.3 up to the nearest multiple of 1", { formula: "=CEILING.PRECISE(4.3)", expected: 5 }],
    ["rounds -4.3 toward zero to the nearest multiple of 1", { formula: "=CEILING.PRECISE(-4.3)", expected: -4 }],
    ["rounds 4.3 up to the nearest multiple of 2", { formula: "=CEILING.PRECISE(4.3, 2)", expected: 6 }],
    ["treats a negative significance the same as 2", { formula: "=CEILING.PRECISE(4.3,-2)", expected: 6 }],
    ["rounds -4.3 toward zero to the nearest multiple of 2", { formula: "=CEILING.PRECISE(-4.3,2)", expected: -4 }],
    ["rounds -4.3 with a negative significance", { formula: "=CEILING.PRECISE(-4.3,-2)", expected: -4 }],
  ]);
});

describe("ISO.CEILING - Microsoft Support", () => {
  auditCases([
    ["rounds 4.3 up to the nearest multiple of 1", { formula: "=ISO.CEILING(4.3)", expected: 5 }],
    ["rounds -4.3 up to the nearest multiple of 1", { formula: "=ISO.CEILING(-4.3)", expected: -4 }],
    ["rounds 4.3 up to the nearest multiple of 2", { formula: "=ISO.CEILING(4.3, 2)", expected: 6 }],
    ["treats a negative significance the same as 2", { formula: "=ISO.CEILING(4.3,-2)", expected: 6 }],
    ["rounds -4.3 up to the nearest multiple of 2", { formula: "=ISO.CEILING(-4.3,2)", expected: -4 }],
    ["rounds -4.3 up to the nearest multiple of -2", { formula: "=ISO.CEILING(-4.3,-2)", expected: -4 }],
  ]);
});

describe("FLOOR - Microsoft Support", () => {
  auditCases([
    ["rounds 3.7 down to the nearest multiple of 2", { formula: "=FLOOR(3.7,2)", expected: 2 }],
    ["rounds -2.5 down to the nearest multiple of -2", { formula: "=FLOOR(-2.5,-2)", expected: -2 }],
    ["returns #NUM! when the arguments have different signs", { formula: "=FLOOR(2.5,-2)", expected: numError }],
    [
      "rounds 1.58 down to the nearest multiple of 0.1",
      { formula: "=FLOOR(1.58,0.1)", expected: sourceApprox("1.5") },
    ],
    [
      "rounds 0.234 down to the nearest multiple of 0.01",
      { formula: "=FLOOR(0.234,0.01)", expected: sourceApprox("0.23") },
    ],
  ]);
});

describe("FLOOR.MATH - Microsoft Support", () => {
  auditCases([
    [
      "rounds 24.3 down to the nearest multiple of 5",
      { formula: "=FLOOR.MATH(24.3,5)", expected: 20 },
    ],
    ["rounds 6.7 down to the nearest integer", { formula: "=FLOOR.MATH(6.7)", expected: 6 }],
    [
      "rounds -8.1 away from zero to the nearest multiple of 2",
      { formula: "=FLOOR.MATH(-8.1,2)", expected: -10 },
    ],
    [
      "reverses the negative rounding direction with a non-zero mode",
      { formula: "=FLOOR.MATH(-5.5,2,-1)", expected: -4 },
    ],
  ]);
});

describe("FLOOR.PRECISE - Microsoft Support", () => {
  auditCases([
    ["rounds -3.2 down to the nearest multiple of -1", { formula: "=FLOOR.PRECISE(-3.2,-1)", expected: -4 }],
    ["rounds 3.2 down to the nearest multiple of 1", { formula: "=FLOOR.PRECISE(3.2, 1)", expected: 3 }],
    ["rounds -3.2 down to the nearest multiple of 1", { formula: "=FLOOR.PRECISE(-3.2, 1)", expected: -4 }],
    ["rounds 3.2 down to the nearest multiple of -1", { formula: "=FLOOR.PRECISE(3.2,-1)", expected: 3 }],
    ["defaults the significance to 1", { formula: "=FLOOR.PRECISE(3.2)", expected: 3 }],
  ]);
});

describe("MROUND - Microsoft Support", () => {
  auditCases([
    ["rounds 10 to the nearest multiple of 3", { formula: "=MROUND(10, 3)", expected: 9 }],
    ["rounds -10 to the nearest multiple of -3", { formula: "=MROUND(-10, -3)", expected: -9 }],
    [
      "rounds 1.3 to the nearest multiple of 0.2",
      { formula: "=MROUND(1.3, 0.2)", expected: sourceApprox("1.4") },
    ],
    ["returns #NUM! when the arguments have different signs", { formula: "=MROUND(5, -2)", expected: numError }],
    [
      "returns #NUM! when the multiple is zero (Excel contract)",
      { formula: "=MROUND(5, 0)", expected: numError },
    ],
  ]);
});

describe("CEILING sign-mismatch - Microsoft Support", () => {
  auditCases([
    [
      "legacy CEILING errors on mixed signs per MS docs",
      { formula: "=CEILING(-5, 2)", expected: numError },
    ],
  ]);
});

describe("FACT - Microsoft Support", () => {
  auditCases([
    ["returns the factorial of 5", { formula: "=FACT(5)", expected: 120 }],
    ["truncates 1.9 before taking the factorial", { formula: "=FACT(1.9)", expected: 1 }],
    ["returns 1 for FACT(0)", { formula: "=FACT(0)", expected: 1 }],
    ["returns #NUM! for a negative input", { formula: "=FACT(-1)", expected: numError }],
    ["returns 1 for FACT(1)", { formula: "=FACT(1)", expected: 1 }],
    [
      "returns #NUM! on any negative fractional input (truncation must not precede domain check)",
      { formula: "=FACT(-0.5)", expected: numError },
    ],
    [
      "computes FACT(170) near the IEEE-754 boundary",
      { formula: "=FACT(170)", expected: sourceApprox("7.257415615307994e306") },
    ],
    [
      "returns #NUM! for FACT(171) (overflow past Number.MAX_VALUE)",
      { formula: "=FACT(171)", expected: numError },
    ],
  ]);
});

describe("FACTDOUBLE - Microsoft Support", () => {
  auditCases([
    ["returns the double factorial of 6", { formula: "=FACTDOUBLE(6)", expected: 48 }],
    ["returns the double factorial of 7", { formula: "=FACTDOUBLE(7)", expected: 105 }],
    [
      "returns #NUM! on any negative fractional input (truncation must not precede domain check)",
      { formula: "=FACTDOUBLE(-0.5)", expected: numError },
    ],
  ]);
});

describe("COMBIN - Microsoft Support", () => {
  auditCases([
    ["returns the number of two-person teams from 8 candidates", { formula: "=COMBIN(8,2)", expected: 28 }],
    [
      "returns #NUM! when number_chosen exceeds number",
      { formula: "=COMBIN(3,5)", expected: numError },
    ],
    [
      "returns #NUM! on any negative fractional input (truncation must not precede domain check)",
      { formula: "=COMBIN(-0.5, 0)", expected: numError },
    ],
  ]);
});

describe("COMBINA - Microsoft Support", () => {
  auditCases([
    ["returns the number of combinations with repetition for 4 and 3", { formula: "=COMBINA(4,3)", expected: 20 }],
    ["returns the number of combinations with repetition for 10 and 3", { formula: "=COMBINA(10,3)", expected: 220 }],
  ]);
});

describe("GCD - Microsoft Support", () => {
  auditCases([
    ["returns the greatest common divisor of 5 and 2", { formula: "=GCD(5, 2)", expected: 1 }],
    ["returns the greatest common divisor of 24 and 36", { formula: "=GCD(24, 36)", expected: 12 }],
    ["returns the greatest common divisor of 7 and 1", { formula: "=GCD(7, 1)", expected: 1 }],
    ["returns the greatest common divisor of 5 and 0", { formula: "=GCD(5, 0)", expected: 5 }],
  ]);
});

describe("LCM - Microsoft Support (pt-PT source values)", () => {
  auditCases([
    ["returns the least common multiple of 5 and 2", { formula: "=LCM(5, 2)", expected: 10 }],
    ["returns the least common multiple of 24 and 36", { formula: "=LCM(24, 36)", expected: 72 }],
  ]);
});

describe("MULTINOMIAL - Microsoft Support (da-DK source values)", () => {
  auditCases([
    ["returns the multinomial coefficient for 2, 3, and 4", { formula: "=MULTINOMIAL(2, 3, 4)", expected: 1260 }],
  ]);
});

describe("SERIESSUM - Microsoft Support", () => {
  auditCases([
    [
      "builds x with PI()/4 from the example sheet",
      { formula: "=PI()/4", expected: sourceApprox("0.785398163") },
    ],
    [
      "builds the second coefficient with -1/FACT(2)",
      { formula: "=-1/FACT(2)", expected: sourceApprox("-0.5") },
    ],
    [
      "builds the third coefficient with 1/FACT(4)",
      { formula: "=1/FACT(4)", expected: sourceApprox("0.041666667") },
    ],
    [
      "builds the fourth coefficient with -1/FACT(6)",
      { formula: "=-1/FACT(6)", expected: sourceApprox("-0.001388889") },
    ],
    [
      "approximates the cosine of PI()/4 with the A3:A7 example values",
      {
        formula: "=SERIESSUM(A3,0,2,A4:A7)",
        cells: {
          "2,0": 0.785398163,
          "3,0": 1,
          "4,0": -0.5,
          "5,0": 0.041666667,
          "6,0": -0.001388889,
        },
        expected: sourceApprox("0.707103"),
      },
    ],
    [
      "accepts array-constant coefficients, not just range references",
      {
        formula:
          "=SERIESSUM(0.785398163,0,2,{1,-0.5,0.041666667,-0.001388889})",
        expected: sourceApprox("0.707103", 6),
      },
    ],
  ]);
});

describe("SUMSQ - Microsoft Support", () => {
  auditCases([
    ["returns the sum of the squares of 3 and 4", { formula: "=SUMSQ(3, 4)", expected: 25 }],
  ]);
});

describe("ROUND - Microsoft Support", () => {
  auditCases([
    ["rounds 2.15 to one decimal place", { formula: "=ROUND(2.15, 1)", expected: sourceApprox("2.2") }],
    ["rounds 2.149 to one decimal place", { formula: "=ROUND(2.149, 1)", expected: sourceApprox("2.1") }],
    ["rounds -1.475 to two decimal places", { formula: "=ROUND(-1.475, 2)", expected: sourceApprox("-1.48") }],
    ["rounds 21.5 to the nearest 10", { formula: "=ROUND(21.5, -1)", expected: 20 }],
    ["rounds 626.3 to the nearest 1000", { formula: "=ROUND(626.3,-3)", expected: 1000 }],
    ["rounds 1.98 to the nearest 10", { formula: "=ROUND(1.98,-1)", expected: 0 }],
    ["rounds -50.55 to the nearest 100", { formula: "=ROUND(-50.55,-2)", expected: -100 }],
  ]);
});

describe("ROUNDDOWN - Microsoft Support", () => {
  auditCases([
    ["rounds 3.2 down to zero decimal places", { formula: "=ROUNDDOWN(3.2, 0)", expected: 3 }],
    ["rounds 76.9 down to zero decimal places", { formula: "=ROUNDDOWN(76.9,0)", expected: 76 }],
    ["rounds 3.14159 down to three decimal places", { formula: "=ROUNDDOWN(3.14159, 3)", expected: sourceApprox("3.141") }],
    ["rounds -3.14159 toward zero to one decimal place", { formula: "=ROUNDDOWN(-3.14159, 1)", expected: sourceApprox("-3.1") }],
    ["rounds 31415.92654 down to the nearest 100", { formula: "=ROUNDDOWN(31415.92654, -2)", expected: 31400 }],
  ]);
});

describe("ROUNDUP - Microsoft Support", () => {
  auditCases([
    ["rounds 3.2 up to zero decimal places", { formula: "=ROUNDUP(3.2,0)", expected: 4 }],
    ["rounds 76.9 up to zero decimal places", { formula: "=ROUNDUP(76.9,0)", expected: 77 }],
    ["rounds 3.14159 up to three decimal places", { formula: "=ROUNDUP(3.14159, 3)", expected: sourceApprox("3.142") }],
    ["rounds -3.14159 away from zero to one decimal place", { formula: "=ROUNDUP(-3.14159, 1)", expected: sourceApprox("-3.2") }],
    ["rounds 31415.92654 up to the nearest 100", { formula: "=ROUNDUP(31415.92654, -2)", expected: 31500 }],
  ]);
});

describe("ODD - Microsoft Support", () => {
  auditCases([
    ["rounds 1.5 up to the nearest odd integer", { formula: "=ODD(1.5)", expected: 3 }],
    ["keeps 3 at the same odd integer", { formula: "=ODD(3)", expected: 3 }],
    ["rounds 2 up to the nearest odd integer", { formula: "=ODD(2)", expected: 3 }],
    ["keeps -1 at the same odd integer", { formula: "=ODD(-1)", expected: -1 }],
    ["rounds -2 away from zero to the nearest odd integer", { formula: "=ODD(-2)", expected: -3 }],
    [
      "rounds 0 up to 1 per MS docs (documents roundAwayToParity sign-zero bug)",
      { formula: "=ODD(0)", expected: 1 },
    ],
  ]);
});

describe("INT / TRUNC distinguisher - Microsoft Support", () => {
  auditCases([
    ["INT(-2.5) rounds toward negative infinity", { formula: "=INT(-2.5)", expected: -3 }],
    ["TRUNC(-2.5) truncates toward zero", { formula: "=TRUNC(-2.5)", expected: -2 }],
    ["INT(2.5) rounds down to 2", { formula: "=INT(2.5)", expected: 2 }],
    ["TRUNC(2.5) truncates to 2", { formula: "=TRUNC(2.5)", expected: 2 }],
    [
      "TRUNC with omitted num_digits defaults to 0",
      { formula: "=TRUNC(2.5678)", expected: 2 },
    ],
  ]);
});

describe("PERMUT - Microsoft Support", () => {
  auditCases([
    [
      "returns the number of 2-permutations of 5 (documents unimplemented PERMUT)",
      { formula: "=PERMUT(5,2)", expected: 20 },
    ],
    [
      "truncates both arguments before computing permutations",
      { formula: "=PERMUT(5.9,2.1)", expected: 20 },
    ],
    [
      "returns #NUM! when number is zero",
      { formula: "=PERMUT(0,0)", expected: numError },
    ],
  ]);
});

describe("PERMUTATIONA - Microsoft Support", () => {
  auditCases([
    [
      "returns the number of 2-permutations with repetition of 3 (documents unimplemented PERMUTATIONA)",
      { formula: "=PERMUTATIONA(3,2)", expected: 9 },
    ],
    [
      "returns 1 for the zero-objects zero-chosen case",
      { formula: "=PERMUTATIONA(0,0)", expected: 1 },
    ],
    [
      "returns #NUM! when zero objects are asked to fill a positive-length permutation",
      { formula: "=PERMUTATIONA(0,2)", expected: numError },
    ],
  ]);
});
