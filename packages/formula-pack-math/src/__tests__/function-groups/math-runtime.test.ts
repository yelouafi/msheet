import { afterEach, describe, it, vi } from "vitest";
import { SpreadsheetError } from "@msheet/core/errors";
import {
  ErrorType,
  approx,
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

afterEach(() => {
  vi.restoreAllMocks();
});

describe("math runtime regression coverage", () => {
  describe("scalar helpers", () => {
    runCases([
      ["evaluates core scalar math helpers", { formula: "=ABS(-5)+ROUND(3.14159,2)+MOD(10,3)", expected: 9.14 }],
      ["rounds halves away from zero", { formula: "=ROUND(1.005,2)-ROUND(-1.005,2)", expected: 2.02 }],
      ["evaluates POWER and rejects invalid powers", { formula: "=POWER(2,10)", expected: 1024 }],
      ["returns #NUM! for negative fractional powers", { formula: "=POWER(-1,0.5)", expected: err(ErrorType.NUM) }],
      ["returns #NUM! for power overflow", { formula: "=POWER(10,400)", expected: err(ErrorType.NUM) }],
      ["evaluates rounding, integer, and parity scalar helpers", {
        formula: "=ROUNDUP(3.14159,3)+ROUNDUP(-3.14159,1)+ROUNDDOWN(3.14159,3)+ROUNDDOWN(-3.14159,1)+TRUNC(-8.9)+QUOTIENT(5,2)+QUOTIENT(-10,3)+EVEN(3)+EVEN(-1)+ODD(1.5)+ODD(-2)",
        expected: approx(-7.017),
      }],
      ["evaluates constants, roots, logs, and angle conversion", {
        formula: "=PI()+SQRT(81)+SQRTPI(9)+SIGN(-42)+SIGN(0)+SIGN(42)+EXP(1)+LN(EXP(3))+LOG(8,2)+LOG(1000)+LOG10(100000)+RADIANS(180)+DEGREES(PI())",
        expected: approx(217.31882869, 8),
      }],
      ["evaluates scalar trig, inverse trig, and hyperbolic helpers", {
        formula: "=COS(PI())+SIN(PI()/2)+TAN(PI()/4)+ACOS(-0.5)+ASIN(0.5)+ATAN(1)+ATAN2(-1,-1)+COSH(4)+SINH(-2)+TANH(0.5)+ACOSH(2)+ASINH(-2)+ATANH(0.76159416)",
        expected: approx(27.06400957, 8),
      }],
      ["evaluates reciprocal scalar trig helpers", {
        formula: "=ACOT(2)+ACOT(-1)+COT(PI()/4)+CSC(PI()/2)+SEC(PI()/3)+ACOTH(2)+COTH(2)+CSCH(1.5)+SECH(1.5)",
        expected: approx(9.30120144, 8),
      }],
      ["enforces reciprocal hyperbolic trig bounds", { formula: "=COTH(134217728)", expected: err(ErrorType.NUM) }],
      ["supports localized French scalar math helpers", {
        formula: "=RACINE(81)+SQRTPI(9)+SIGNE(-5)+DEGRES(PI())+ARRONDI.SUP(3,14159;3)+ARRONDI.INF(-3,14159;1)+TRONQUE(-8,9)+PAIR(1,5)+IMPAIR(-2)",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: approx(184.35936155, 8),
      }],
      ["supports localized French scalar trig helpers", {
        formula: "=COS(PI())+SIN(PI()/2)+ATAN2(-1;-1)+TANH(0,5)+ACOSH(2)+ATANH(0,5)",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: approx(-0.02781329, 8),
      }],
      ["supports localized French reciprocal trig helpers", {
        formula: "=ACOT(2)+COT(PI()/4)+SEC(PI()/3)+ACOTH(2)+COTH(0,5)+CSCH(1,5)+SECH(1,5)",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: approx(7.07164564, 8),
      }],
      ["evaluates scalar significance rounding and combinatorics helpers", {
        formula: "=CEILING(2.5,2)+CEILING(-2.5,2)+CEILING(-4,2)+CEILING.MATH(-5.5,2,-1)+CEILING.MATHS(-5.5,2,-1)+CEILING.PRECISE(-4.3,-2)+ISO.CEILING(-4.3,2)+FLOOR(2.5,2)+FLOOR(-2.5,2)+FLOOR.MATH(-5.5,2,-1)+FLOOR.PRECISE(-3.2,1)+MROUND(1.3,0.2)+FACT(5)+FACTDOUBLE(7)+COMBIN(8,2)+COMBINA(4,3)",
        expected: approx(242.4),
      }],
      ["supports localized French significance and combinatorics helpers", {
        formula: "=PLAFOND(2,5;2)+PLAFOND.MATH(-5,5;2;-1)+PLAFOND.PRECIS(-4,3;-2)+ISO.PLAFOND(-4,3;2)+PLANCHER(2,5;2)+PLANCHER.MATH(-5,5;2;-1)+PLANCHER.PRECIS(-3,2;1)+ARRONDI.AU.MULTIPLE(1,3;0,2)+FACT(5)+FACTDOUBLE(7)+COMBIN(8;2)+COMBINA(4;3)",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: approx(258.4),
      }],
      ["evaluates scalar integer and series helpers", {
        formula: '=GCD(24,36,54)+LCM(5,6,15)+MULTINOMIAL(2,3,4)+SUMSQ(3,"4",A1:B2)+SERIESSUM(PI()/4,0,2,A3:A6)',
        cells: {
          "0,0": 1,
          "0,1": "skip",
          "1,0": true,
          "1,1": new SpreadsheetError(ErrorType.NA),
          "2,0": 1,
          "3,0": -0.5,
          "4,0": 1 / 24,
          "5,0": -1 / 720,
        },
        expected: approx(1322.707103215, 9),
      }],
      ["supports localized French scalar integer and series helpers", {
        formula: "=PGCD(24;36;54)+PPCM(5;6;15)+MULTINOMIALE(2;3;4)+SOMME.CARRES(3;4)+SOMME.SERIES(PI()/4;0;2;A1:A4)",
        cells: { "0,0": 1, "1,0": -0.5, "2,0": 1 / 24, "3,0": -1 / 720 },
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: approx(1321.707103215, 9),
      }],
      ["returns #NUM! for invalid scalar math domains", { formula: "=SQRT(-1)", expected: err(ErrorType.NUM) }],
      ["returns #DIV/0! for invalid log base", { formula: "=LOG(10,1)", expected: err(ErrorType.DIV0) }],
      ["returns #DIV/0! for reciprocal trig singularities", { formula: "=COT(0)", expected: err(ErrorType.DIV0) }],
      ["returns #VALUE! for invalid rounding arity", { formula: "=ROUNDUP(1)", expected: err(ErrorType.VALUE) }],
      ["returns #NUM! for invalid combinatorics domains", { formula: "=COMBIN(2,3)", expected: err(ErrorType.NUM) }],
      ["returns #VALUE! for invalid series inputs", { formula: '=SERIESSUM(1,0,2,"oops")', expected: err(ErrorType.VALUE) }],
      ["returns #NUM! for non-integer RANDBETWEEN bounds", { formula: "=RANDBETWEEN(4.2,4.8)", expected: err(ErrorType.NUM) }],
    ]);

    it("produces deterministic random scalar results when randomness is mocked", () => {
      vi.spyOn(Math, "random")
        .mockReturnValueOnce(0.125)
        .mockReturnValueOnce(0)
        .mockReturnValueOnce(0.999999);

      runAuditCase({ formula: "=RAND()+RANDBETWEEN(1.2,3.8)+RANDBETWEEN(1.2,3.8)", expected: 5.125 });
    });

    it("supports localized French random helpers", () => {
      vi.spyOn(Math, "random").mockReturnValueOnce(0.25).mockReturnValueOnce(0.75);

      runAuditCase({
        formula: "=ALEA()+ALEA.ENTRE.BORNES(1,2;3,8)",
        dialect: { decimalSeparator: "," },
        context: { decimalSeparator: "," },
        expected: 3.25,
      });
    });
  });

  describe("array lifting", () => {
    runCases([
      ["lifts unary math helpers over arrays", {
        formula: "=ABS(A1:A3)+INT(A1:A3)+ROUND(A1:A3,B1:B3)+ROUNDDOWN(A1:A3,B1:B3)+ROUNDUP(A1:A3,B1:B3)+TRUNC(A1:A3,B1:B3)",
        cells: {
          "0,0": -5.4,
          "1,0": 3.14159,
          "2,0": 31415.92654,
          "0,1": 0,
          "1,1": 2,
          "2,1": -2,
        },
        expected: matrix([[-21.6], [18.71159], [approx(188530.92654)]]),
      }],
      ["lifts unary approximate math helpers over arrays", {
        formula: "=SQRT(A1:A4)+SQRTPI(A1:A4)+SIGN(A1:A4)+EXP(A1:A4)+LN(A1:A4)+LOG10(A1:A4)",
        cells: { "0,0": 4, "1,0": 9, "2,0": -1, "3,0": 0 },
        expected: matrix([
          [approx(63.13141209, 8)],
          [approx(8115.55275621, 8)],
          [err(ErrorType.NUM)],
          [err(ErrorType.NUM)],
        ]),
      }],
      ["lifts angle conversion helpers over arrays", {
        formula: "=RADIANS(A1:A4)+DEGREES(B1:B4)",
        cells: {
          "0,0": 0,
          "1,0": 180,
          "2,0": -90,
          "3,0": 360,
          "0,1": 0,
          "1,1": Math.PI,
          "2,1": -Math.PI / 2,
          "3,1": 2 * Math.PI,
        },
        expected: matrix([[0], [approx(183.14159265, 8)], [approx(-91.57079633, 8)], [approx(366.28318531, 8)]]),
      }],
      ["lifts binary math helpers over arrays and preserves per-cell errors", {
        formula: "=LOG(A1:A4,B1:B4)+LOG(C1:C4)+MOD(D1:D4,E1:E4)+POWER(F1:F4,G1:G4)+QUOTIENT(H1:H4,I1:I4)",
        cells: {
          "0,0": 8,
          "1,0": 1000,
          "2,0": 10,
          "3,0": 16,
          "0,1": 2,
          "1,1": 10,
          "2,1": 1,
          "3,1": 0,
          "0,2": 10,
          "1,2": 100,
          "2,2": -10,
          "3,2": 1000,
          "0,3": 10,
          "1,3": -10,
          "2,3": 5,
          "3,3": 7,
          "0,4": 3,
          "1,4": 3,
          "2,4": 0,
          "3,4": -4,
          "0,5": 2,
          "1,5": 3,
          "2,5": 4,
          "3,5": 5,
          "0,6": 2,
          "1,6": 3,
          "2,6": 0.5,
          "3,6": 2,
          "0,7": 5,
          "1,7": -10,
          "2,7": 9,
          "3,7": 1,
          "0,8": 2,
          "1,8": 3,
          "2,8": 0,
          "3,8": -4,
        },
        expected: matrix([[11], [31], [err(ErrorType.DIV0)], [err(ErrorType.NUM)]]),
      }],
      ["lifts ATAN2 and significance-rounding helpers over arrays", {
        formula: "=ATAN2(A1:A4,B1:B4)+CEILING(C1:C4,D1:D4)+FLOOR(C1:C4,D1:D4)+CEILING.MATH(E1:E4,F1:F4,G1:G4)+FLOOR.MATH(E1:E4,F1:F4,G1:G4)+CEILING.PRECISE(H1:H4,I1:I4)+ISO.CEILING(H1:H4)+FLOOR.PRECISE(H1:H4,I1:I4)+MROUND(J1:J4,K1:K4)",
        cells: {
          "0,0": 1,
          "1,0": -1,
          "2,0": 0,
          "3,0": 2,
          "0,1": 0,
          "1,1": -1,
          "2,1": 0,
          "3,1": 2,
          "0,2": 2.5,
          "1,2": -2.5,
          "2,2": 0,
          "3,2": 3.5,
          "0,3": 2,
          "1,3": 2,
          "2,3": 5,
          "3,3": -2,
          "0,4": -5.5,
          "1,4": -5.5,
          "2,4": 4.2,
          "3,4": 0,
          "0,5": 2,
          "1,5": 2,
          "2,5": -2,
          "3,5": 5,
          "0,6": -1,
          "1,6": 0,
          "2,6": 0,
          "3,6": 0,
          "0,7": -4.3,
          "1,7": 4.3,
          "2,7": 0,
          "3,7": 7.1,
          "0,8": -2,
          "1,8": 2,
          "2,8": 5,
          "3,8": 0.5,
          "0,9": 1.3,
          "1,9": -1.3,
          "2,9": 0,
          "3,9": 5,
          "0,10": 0.2,
          "1,10": -0.2,
          "2,10": 2,
          "3,10": -2,
        },
        expected: matrix([[approx(-16.6)], [approx(-4.75619449, 8)], [err(ErrorType.DIV0)], [err(ErrorType.NUM)]]),
      }],
      ["lifts trigonometric helpers over arrays", {
        formula: "=SIN(A1:A4)+COS(A1:A4)+TAN(B1:B4)+ACOS(C1:C4)+ASIN(C1:C4)+ATAN(D1:D4)+ACOT(D1:D4)+SINH(D1:D4)+COSH(D1:D4)+TANH(D1:D4)+ASINH(D1:D4)",
        cells: {
          "0,0": 0,
          "1,0": Math.PI / 6,
          "2,0": Math.PI / 4,
          "3,0": -Math.PI / 4,
          "0,1": 0,
          "1,1": Math.PI / 4,
          "2,1": -Math.PI / 4,
          "3,1": Math.PI,
          "0,2": -1,
          "1,2": -0.5,
          "2,2": 0.5,
          "3,2": 2,
          "0,3": -2,
          "1,3": -0.5,
          "2,3": 0.5,
          "3,3": 2,
        },
        expected: matrix([
          [approx(1.86926488, 8)],
          [approx(5.17081973, 8)],
          [approx(6.14785647, 8)],
          [err(ErrorType.NUM)],
        ]),
      }],
      ["lifts reciprocal trig helpers over arrays", {
        formula: "=COT(A1:A4)+CSC(B1:B4)+SEC(C1:C4)+ACOSH(D1:D4)+ATANH(E1:E4)+COTH(F1:F4)+CSCH(F1:F4)+SECH(F1:F4)+ACOTH(F1:F4)",
        cells: {
          "0,0": Math.PI / 4,
          "1,0": -Math.PI / 4,
          "2,0": 0,
          "3,0": Math.PI,
          "0,1": Math.PI / 2,
          "1,1": Math.PI / 6,
          "2,1": Math.PI,
          "3,1": -Math.PI / 2,
          "0,2": 0,
          "1,2": Math.PI / 3,
          "2,2": Math.PI / 2,
          "3,2": Math.PI,
          "0,3": 1,
          "1,3": 2,
          "2,3": 0.5,
          "3,3": 3,
          "0,4": -0.5,
          "1,4": 0,
          "2,4": 0.5,
          "3,4": 1,
          "0,5": 2,
          "1,5": 0,
          "2,5": 1.5,
          "3,5": -2,
        },
        expected: matrix([
          [approx(4.57883751, 8)],
          [err(ErrorType.DIV0)],
          [err(ErrorType.DIV0)],
          [err(ErrorType.DIV0)],
        ]),
      }],
      ["lifts SERIESSUM over scalar selector args while keeping coefficients aggregate-only", {
        formula: "=SERIESSUM(A1:A3,B1:B3,C1:C3,D1:E1)",
        cells: {
          "0,0": 2,
          "1,0": 3,
          "2,0": 4,
          "0,1": 0,
          "1,1": 1,
          "2,1": 0,
          "0,2": 1,
          "1,2": 2,
          "2,2": 1,
          "0,3": 1,
          "0,4": 2,
        },
        expected: matrix([[5], [57], [9]]),
      }],
      ["lifts ERF over arrays", {
        formula: "=ERF(A1:A3,B1:B3)",
        cells: { "0,0": 0, "1,0": 0.5, "2,0": 1, "0,1": 1, "1,1": 1.5, "2,1": 2 },
        expected: matrix([[approx(0.84270079295, 11)], [approx(0.44560526866, 11)], [approx(0.15262147207, 11)]]),
      }],
      ["lifts ERFC.PRECISE over arrays", {
        formula: "=ERFC.PRECISE(A1:A3)",
        cells: { "0,0": 0, "1,0": 0.5, "2,0": 1 },
        expected: matrix([[1], [approx(0.47950012219, 11)], [approx(0.15729920705, 11)]]),
      }],
      ["lifts GAMMALN over arrays with per-cell errors", {
        formula: "=GAMMALN(A1:A4)",
        cells: { "0,0": 1, "1,0": 2, "2,0": -1, "3,0": "oops" },
        expected: matrix([[approx(0)], [0], [err(ErrorType.NUM)], [err(ErrorType.VALUE)]]),
      }],
      ["lifts GAMMALN.PRECISE over arrays with per-cell errors", {
        formula: "=GAMMALN.PRECISE(A1:A4)",
        cells: { "0,0": 1, "1,0": 2, "2,0": -1, "3,0": "oops" },
        expected: matrix([[approx(0)], [0], [err(ErrorType.NUM)], [err(ErrorType.VALUE)]]),
      }],
      ["returns #VALUE! for mismatched lifted math helper shapes", {
        formula: "=ROUND(A1:A3,B1:B2)",
        cells: { "0,0": 1.5, "1,0": 2.5, "2,0": 3.5, "0,1": 0, "1,1": 1 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted LOG shapes", {
        formula: "=LOG(A1:A3,B1:B2)",
        cells: { "0,0": 1.5, "1,0": 2.5, "2,0": 3.5, "0,1": 0, "1,1": 1 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted ATAN2 shapes", {
        formula: "=ATAN2(A1:A3,B1:B2)",
        cells: { "0,0": 1.5, "1,0": 2.5, "2,0": 3.5, "0,1": 0, "1,1": 1 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted CEILING.MATH shapes", {
        formula: "=CEILING.MATH(A1:A3,B1:B2,1)",
        cells: { "0,0": 1.5, "1,0": 2.5, "2,0": 3.5, "0,1": 0, "1,1": 1 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted ERF shapes", {
        formula: "=ERF(A1:A3,B1:B2)",
        cells: { "0,0": 1.5, "1,0": 2.5, "2,0": 3.5, "0,1": 0, "1,1": 1 },
        expected: err(ErrorType.VALUE),
      }],
      ["returns #VALUE! for mismatched lifted COMBIN shapes", {
        formula: "=COMBIN(A1:A3,B1:B2)",
        cells: { "0,0": 1.5, "1,0": 2.5, "2,0": 3.5, "0,1": 0, "1,1": 1 },
        expected: err(ErrorType.VALUE),
      }],
    ]);

    it("lifts discrete math helpers over arrays and preserves per-cell errors", () => {
      vi.spyOn(Math, "random")
        .mockReturnValueOnce(0)
        .mockReturnValueOnce(0.5)
        .mockReturnValueOnce(0.999999);

      runAuditCase({
        formula: "=EVEN(A1:A3)+FACT(A1:A3)+COMBIN(A1:A3,B1:B3)+BITAND(C1:C3,D1:D3)+DELTA(E1:E3,F1:F3)+RANDBETWEEN(G1:G3,H1:H3)",
        cells: {
          "0,0": 3,
          "1,0": -1,
          "2,0": 4,
          "3,0": 0.5,
          "0,1": 1,
          "1,1": 2,
          "2,1": 1,
          "3,1": -1,
          "0,2": 5,
          "1,2": 7,
          "2,2": 8,
          "0,3": 3,
          "1,3": 2,
          "2,3": -1,
          "0,4": 1,
          "1,4": 3,
          "2,4": 5,
          "0,5": 1,
          "1,5": 4,
          "2,5": 4,
          "0,6": 1.2,
          "1,6": 1.2,
          "2,6": 4.2,
          "0,7": 3.8,
          "1,7": 3.8,
          "2,7": 5.8,
        },
        expected: matrix([[17], [err(ErrorType.NUM)], [err(ErrorType.NUM)]]),
      });
    });
  });
});
