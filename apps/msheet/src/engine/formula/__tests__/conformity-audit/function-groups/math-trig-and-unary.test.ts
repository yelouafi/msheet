import { describe, it } from "vitest";
import { ErrorType } from "../../../../core/errors";
import { runAuditCase, type AuditFormulaCase } from "../harness";

const numError = { kind: "error" as const, error: ErrorType.NUM };
const div0Error = { kind: "error" as const, error: ErrorType.DIV0 };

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

describe("ABS - Microsoft Support", () => {
  auditCases([
    ["returns the absolute value of 2", { formula: "=ABS(2)", expected: 2 }],
    ["returns the absolute value of -2", { formula: "=ABS(-2)", expected: 2 }],
    [
      "uses the A2 example value of -4",
      { formula: "=ABS(A2)", cells: { "1,0": -4 }, expected: 4 },
    ],
  ]);
});

describe("ACOS - Microsoft Support", () => {
  auditCases([
    [
      "returns the arccosine of -0.5 in radians",
      { formula: "=ACOS(-0.5)", expected: sourceApprox("2.094395102") },
    ],
    [
      "converts the arccosine of -0.5 to degrees inline",
      { formula: "=ACOS(-0.5)*180/PI()", expected: sourceApprox("120", 10) },
    ],
    [
      "converts the arccosine of -0.5 to degrees with DEGREES",
      { formula: "=DEGREES(ACOS(-0.5))", expected: sourceApprox("120", 10) },
    ],
    [
      "returns #NUM! for arguments outside [-1, 1]",
      { formula: "=ACOS(-2)", expected: numError },
    ],
  ]);
});

describe("ACOSH - Microsoft Support", () => {
  auditCases([
    ["returns 0 for ACOSH(1)", { formula: "=ACOSH(1)", expected: 0 }],
    [
      "returns the inverse hyperbolic cosine of 10",
      { formula: "=ACOSH(10)", expected: sourceApprox("2.9932228") },
    ],
    [
      "returns #NUM! for arguments less than 1",
      { formula: "=ACOSH(0.5)", expected: numError },
    ],
  ]);
});

describe("ACOT - Microsoft Support", () => {
  auditCases([
    [
      "returns the arccotangent of 2 in radians",
      { formula: "=ACOT(2)", expected: sourceApprox("0.4636") },
    ],
  ]);
});

describe("ACOTH - Microsoft Support", () => {
  auditCases([
    [
      "returns the hyperbolic arccotangent of 6",
      { formula: "=ACOTH(6)", expected: sourceApprox("0.168") },
    ],
    [
      "returns #NUM! at the negative boundary ACOTH(-1)",
      { formula: "=ACOTH(-1)", expected: numError },
    ],
  ]);
});

describe("ASIN - Microsoft Support", () => {
  auditCases([
    [
      "returns the arcsine of -0.5 in radians",
      { formula: "=ASIN(-0.5)", expected: sourceApprox("-0.523598776") },
    ],
    [
      "converts the arcsine of -0.5 to degrees inline",
      { formula: "=ASIN(-0.5)*180/PI()", expected: sourceApprox("-30", 10) },
    ],
    [
      "converts the arcsine of -0.5 to degrees with DEGREES",
      { formula: "=DEGREES(ASIN(-0.5))", expected: sourceApprox("-30", 10) },
    ],
    [
      "returns #NUM! for arguments outside [-1, 1]",
      { formula: "=ASIN(2)", expected: numError },
    ],
  ]);
});

describe("ASINH - Microsoft Support", () => {
  auditCases([
    [
      "returns the inverse hyperbolic sine of -2.5",
      { formula: "=ASINH(-2.5)", expected: sourceApprox("-1.647231146") },
    ],
    [
      "returns the inverse hyperbolic sine of 10",
      { formula: "=ASINH(10)", expected: sourceApprox("2.99822295") },
    ],
  ]);
});

describe("ATAN - Microsoft Support", () => {
  auditCases([
    [
      "returns the arctangent of 1 in radians",
      { formula: "=ATAN(1)", expected: sourceApprox("0.785398163") },
    ],
    [
      "converts the arctangent of 1 to degrees inline",
      { formula: "=ATAN(1)*180/PI()", expected: sourceApprox("45", 10) },
    ],
    [
      "converts the arctangent of 1 to degrees with DEGREES",
      { formula: "=DEGREES(ATAN(1))", expected: sourceApprox("45", 10) },
    ],
  ]);
});

describe("ATAN2 - Microsoft Support", () => {
  auditCases([
    [
      "returns the arctangent of the point 1,1 in radians",
      { formula: "=ATAN2(1, 1)", expected: sourceApprox("0.785398163") },
    ],
    [
      "returns the arctangent of the point -1,-1 in radians",
      { formula: "=ATAN2(-1, -1)", expected: sourceApprox("-2.35619449") },
    ],
    [
      "converts the point -1,-1 example to degrees inline",
      { formula: "=ATAN2(-1, -1)*180/PI()", expected: sourceApprox("-135", 10) },
    ],
    [
      "converts the point -1,-1 example to degrees with DEGREES",
      { formula: "=DEGREES(ATAN2(-1, -1))", expected: sourceApprox("-135", 10) },
    ],
    [
      "respects Excel arg order (x_num first, y_num second) for (3, 4)",
      { formula: "=ATAN2(3, 4)", expected: sourceApprox("0.9273", 4) },
    ],
    [
      "returns #DIV/0! at the origin (0, 0)",
      { formula: "=ATAN2(0, 0)", expected: div0Error },
    ],
  ]);
});

describe("ATANH - Microsoft Support", () => {
  auditCases([
    [
      "returns the inverse hyperbolic tangent of 0.76159416",
      { formula: "=ATANH(0.76159416)", expected: sourceApprox("1.00000001") },
    ],
    [
      "returns the inverse hyperbolic tangent of -0.1",
      { formula: "=ATANH(-0.1)", expected: sourceApprox("-0.100335348") },
    ],
    [
      "returns #NUM! at the positive boundary ATANH(1)",
      { formula: "=ATANH(1)", expected: numError },
    ],
    [
      "returns #NUM! at the negative boundary ATANH(-1)",
      { formula: "=ATANH(-1)", expected: numError },
    ],
  ]);
});

describe("DEGREES - Microsoft Support", () => {
  auditCases([
    [
      "converts pi radians to degrees",
      { formula: "=DEGREES(PI())", expected: sourceApprox("180", 10) },
    ],
  ]);
});

describe("COS - Microsoft Support", () => {
  auditCases([
    [
      "returns the cosine of 1.047 radians",
      { formula: "=COS(1.047)", expected: sourceApprox("0.5001711") },
    ],
    [
      "returns the cosine of 60 degrees expressed with PI",
      { formula: "=COS(60*PI()/180)", expected: sourceApprox("0.5") },
    ],
    [
      "returns the cosine of 60 degrees expressed with RADIANS",
      { formula: "=COS(RADIANS(60))", expected: sourceApprox("0.5") },
    ],
  ]);
});

describe("COSH - Microsoft Support", () => {
  auditCases([
    [
      "returns the hyperbolic cosine of 4",
      { formula: "=COSH(4)", expected: sourceApprox("27.308233") },
    ],
    [
      "returns the hyperbolic cosine of e",
      { formula: "=COSH(EXP(1))", expected: sourceApprox("7.6101251") },
    ],
  ]);
});

describe("COT - Microsoft Support", () => {
  auditCases([
    [
      "returns the cotangent of 30",
      { formula: "=COT(30)", expected: sourceApprox("-0.156") },
    ],
    [
      "uses the A5 example value of 45",
      { formula: "=COT(A5)", cells: { "4,0": 45 }, expected: sourceApprox("0.617") },
    ],
  ]);
});

describe("COTH - Microsoft Support", () => {
  auditCases([
    [
      "returns the hyperbolic cotangent of 2",
      { formula: "=COTH(2)", expected: sourceApprox("1.037") },
    ],
    [
      "returns #NUM! for |n| >= 2^27 per the documented bound",
      { formula: "=COTH(134217728)", expected: numError },
    ],
  ]);
});

describe("CSC - Microsoft Support", () => {
  auditCases([
    [
      "returns the cosecant of 15",
      { formula: "=CSC(15)", expected: sourceApprox("1.538") },
    ],
  ]);
});

describe("CSCH - Microsoft Support", () => {
  auditCases([
    [
      "returns the hyperbolic cosecant of 1.5",
      { formula: "=CSCH(1.5)", expected: sourceApprox("0.4696") },
    ],
    [
      "returns #NUM! for |n| >= 2^27 per the documented bound",
      { formula: "=CSCH(134217728)", expected: numError },
    ],
  ]);
});

describe("EXP - Microsoft Support", () => {
  auditCases([
    ["returns the approximate value of e", { formula: "=EXP(1)", expected: sourceApprox("2.71828183") }],
    [
      "raises e to the power of 2",
      { formula: "=EXP(2)", expected: sourceApprox("7.3890561") },
    ],
  ]);
});

describe("RADIANS - Microsoft Support", () => {
  auditCases([
    [
      "converts 270 degrees to radians",
      { formula: "=RADIANS(270)", expected: sourceApprox("4.712389") },
    ],
  ]);
});

describe("SEC - Microsoft Support", () => {
  auditCases([
    [
      "returns the secant of 45",
      { formula: "=SEC(45)", expected: sourceApprox("1.90359") },
    ],
    [
      "returns the secant of 30",
      { formula: "=SEC(30)", expected: sourceApprox("6.48292") },
    ],
  ]);
});

describe("SECH - Microsoft Support", () => {
  auditCases([
    [
      "returns the hyperbolic secant of 45",
      { formula: "=SECH(45)", expected: sourceApprox("5.73E-20", 21) },
    ],
    [
      "returns the hyperbolic secant of 30",
      { formula: "=SECH(30)", expected: sourceApprox("1.87E-13", 14) },
    ],
    [
      "returns #NUM! for |n| >= 2^27 per the documented bound",
      { formula: "=SECH(134217728)", expected: numError },
    ],
  ]);
});

describe("SIN - Microsoft Support", () => {
  auditCases([
    [
      "returns the sine of pi radians",
      { formula: "=SIN(PI())", expected: sourceApprox("0", 12) },
    ],
    [
      "returns the sine of pi/2 radians",
      { formula: "=SIN(PI()/2)", expected: sourceApprox("1", 10) },
    ],
    [
      "returns the sine of 30 degrees expressed with PI",
      { formula: "=SIN(30*PI()/180)", expected: sourceApprox("0.5") },
    ],
    [
      "returns the sine of 30 degrees expressed with RADIANS",
      { formula: "=SIN(RADIANS(30))", expected: sourceApprox("0.5") },
    ],
  ]);
});

describe("SINH - Microsoft Support", () => {
  auditCases([
    [
      "returns the probability formula example",
      {
        formula: "=2.868*SINH(0.0342*1.03)",
        expected: sourceApprox("0.1010491"),
      },
    ],
  ]);
});

describe("SIGN - Microsoft Support", () => {
  auditCases([
    ["returns 1 for a positive number", { formula: "=SIGN(10)", expected: 1 }],
    ["returns 0 for 4-4", { formula: "=SIGN(4-4)", expected: 0 }],
    ["returns -1 for a negative number", { formula: "=SIGN(-0.00001)", expected: -1 }],
  ]);
});

describe("SQRT - Microsoft Support", () => {
  auditCases([
    ["returns the square root of 16", { formula: "=SQRT(16)", expected: 4 }],
    [
      "returns #NUM! for the A2 example value of -16",
      { formula: "=SQRT(A2)", cells: { "1,0": -16 }, expected: numError },
    ],
    [
      "avoids #NUM! by applying ABS to the A2 example value",
      { formula: "=SQRT(ABS(A2))", cells: { "1,0": -16 }, expected: 4 },
    ],
  ]);
});

describe("SQRTPI - Microsoft Support", () => {
  auditCases([
    [
      "returns the square root of pi",
      { formula: "=SQRTPI(1)", expected: sourceApprox("1.772454") },
    ],
    [
      "returns the square root of 2*pi",
      { formula: "=SQRTPI(2)", expected: sourceApprox("2.506628") },
    ],
    [
      "returns #NUM! for negative arguments",
      { formula: "=SQRTPI(-1)", expected: numError },
    ],
  ]);
});

describe("TAN - Microsoft Support", () => {
  auditCases([
    [
      "returns the tangent of 0.785 radians",
      { formula: "=TAN(0.785)", expected: sourceApprox("0.99920") },
    ],
    [
      "returns the tangent of 45 degrees expressed with PI",
      { formula: "=TAN(45*PI()/180)", expected: sourceApprox("1", 10) },
    ],
    [
      "returns the tangent of 45 degrees expressed with RADIANS",
      { formula: "=TAN(RADIANS(45))", expected: sourceApprox("1", 10) },
    ],
  ]);
});

describe("TANH - Microsoft Support", () => {
  auditCases([
    [
      "returns the hyperbolic tangent of -2",
      { formula: "=TANH(-2)", expected: sourceApprox("-0.964028") },
    ],
    ["returns the hyperbolic tangent of 0", { formula: "=TANH(0)", expected: 0 }],
    [
      "returns the hyperbolic tangent of 0.5",
      { formula: "=TANH(0.5)", expected: sourceApprox("0.462117") },
    ],
  ]);
});

describe("LN - Microsoft Support", () => {
  auditCases([
    [
      "returns #NUM! for LN(0)",
      { formula: "=LN(0)", expected: numError },
    ],
    [
      "returns #NUM! for negative arguments",
      { formula: "=LN(-1)", expected: numError },
    ],
  ]);
});

describe("Reciprocal trig |n| < 2^27 bound", () => {
  auditCases([
    [
      "COT returns #NUM! for |n| >= 2^27 (MS documented bound)",
      { formula: "=COT(2^27)", expected: numError },
    ],
    [
      "CSC returns #NUM! for |n| >= 2^27 (MS documented bound)",
      { formula: "=CSC(2^27)", expected: numError },
    ],
    [
      "SEC returns #NUM! for |n| >= 2^27 (MS documented bound)",
      { formula: "=SEC(2^27)", expected: numError },
    ],
  ]);
});
