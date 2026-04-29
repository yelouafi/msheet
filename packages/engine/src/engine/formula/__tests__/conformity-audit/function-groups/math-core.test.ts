import { afterEach, describe, it, vi } from "vitest";
import { err, ErrorType, runAuditCase, type AuditFormulaCase } from "../harness";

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

afterEach(() => {
  vi.restoreAllMocks();
});

describe("LN - Microsoft Support", () => {
  auditCases([
    [
      "returns the natural logarithm of 86",
      { formula: "=LN(86)", expected: sourceApprox("4.4543473") },
    ],
    [
      "returns 1 for the natural logarithm of the constant e",
      { formula: "=LN(2.7182818)", expected: sourceApprox("1", 7) },
    ],
    [
      "returns 3 for the natural logarithm of e raised to the power of 3",
      { formula: "=LN(EXP(3))", expected: sourceApprox("3", 10) },
    ],
  ]);
});

describe("LOG - Microsoft Support", () => {
  auditCases([
    [
      "defaults the base to 10 when omitted",
      { formula: "=LOG(10)", expected: sourceApprox("1", 10) },
    ],
    [
      "returns the logarithm of 8 with base 2",
      { formula: "=LOG(8, 2)", expected: sourceApprox("3", 10) },
    ],
    [
      "returns the logarithm of 86 with base e",
      { formula: "=LOG(86, 2.7182818)", expected: sourceApprox("4.4543473") },
    ],
    [
      "returns #NUM! when number is zero",
      { formula: "=LOG(0)", expected: err(ErrorType.NUM) },
    ],
    [
      "returns #NUM! when number is negative",
      { formula: "=LOG(-1)", expected: err(ErrorType.NUM) },
    ],
    [
      "returns #DIV/0! when base is 1 (MS docs: base = 1 -> #DIV/0!; impl currently returns #NUM!)",
      { formula: "=LOG(100,1)", expected: err(ErrorType.DIV0) },
    ],
  ]);
});

describe("LOG10 - Microsoft Support", () => {
  auditCases([
    [
      "returns the base-10 logarithm of 86",
      { formula: "=LOG10(86)", expected: sourceApprox("1.9345") },
    ],
    [
      "returns the base-10 logarithm of 10",
      { formula: "=LOG10(10)", expected: sourceApprox("1", 10) },
    ],
    [
      "returns the base-10 logarithm of 100000",
      { formula: "=LOG10(100000)", expected: sourceApprox("5", 10) },
    ],
    [
      "returns the base-10 logarithm of 10^5",
      { formula: "=LOG10(10^5)", expected: sourceApprox("5", 10) },
    ],
    [
      "returns #NUM! when number is zero",
      { formula: "=LOG10(0)", expected: err(ErrorType.NUM) },
    ],
  ]);
});

describe("INT - Microsoft Support", () => {
  auditCases([
    ["rounds 8.9 down to 8", { formula: "=INT(8.9)", expected: 8 }],
    ["rounds -8.9 down to -9", { formula: "=INT(-8.9)", expected: -9 }],
    [
      "returns the decimal part of the A2 example value",
      { formula: "=A2-INT(A2)", cells: { "1,0": 19.5 }, expected: sourceApprox("0.5") },
    ],
  ]);
});

describe("MOD - Microsoft Support", () => {
  auditCases([
    ["returns the remainder of 3/2", { formula: "=MOD(3, 2)", expected: 1 }],
    ["keeps the divisor sign for -3/2", { formula: "=MOD(-3, 2)", expected: 1 }],
    ["keeps the divisor sign for 3/-2", { formula: "=MOD(3, -2)", expected: -1 }],
    ["keeps the divisor sign for -3/-2", { formula: "=MOD(-3, -2)", expected: -1 }],
    [
      "returns #DIV/0! when divisor is zero",
      { formula: "=MOD(5,0)", expected: err(ErrorType.DIV0) },
    ],
  ]);
});

describe("PI - Microsoft Support", () => {
  auditCases([
    ["returns pi", { formula: "=PI()", expected: sourceApprox("3.141592654") }],
    ["returns pi divided by 2", { formula: "=PI()/2", expected: sourceApprox("1.570796327") }],
    [
      "returns the area of a circle using the A3 example radius",
      { formula: "=PI()*(A3^2)", cells: { "2,0": 3 }, expected: sourceApprox("28.27433388") },
    ],
    [
      "returns #VALUE! when called with any argument (MS: PI takes no args)",
      { formula: "=PI(1)", expected: err(ErrorType.VALUE) },
    ],
  ]);
});

describe("RAND - Microsoft Support", () => {
  it("returns a number greater than or equal to 0 and less than 1", () => {
    vi.spyOn(Math, "random").mockReturnValue(0.25);
    runAuditCase({ formula: "=RAND()", expected: sourceApprox("0.25") });
  });

  it("scales the random value by 100", () => {
    vi.spyOn(Math, "random").mockReturnValue(0.25);
    runAuditCase({ formula: "=RAND()*100", expected: sourceApprox("25") });
  });

  it("uses INT(RAND()*100) to produce a whole number less than 100", () => {
    vi.spyOn(Math, "random").mockReturnValue(0.429);
    runAuditCase({ formula: "=INT(RAND()*100)", expected: 42 });
  });
});

describe("RANDBETWEEN - Microsoft Support", () => {
  it("returns a random number between 1 and 100", () => {
    vi.spyOn(Math, "random").mockReturnValue(0.49);
    runAuditCase({ formula: "=RANDBETWEEN(1,100)", expected: 50 });
  });

  it("returns a random number between -1 and 1", () => {
    vi.spyOn(Math, "random").mockReturnValue(0.5);
    runAuditCase({ formula: "=RANDBETWEEN(-1,1)", expected: 0 });
  });

  it("returns #NUM! when bottom is greater than top", () => {
    runAuditCase({ formula: "=RANDBETWEEN(10,5)", expected: err(ErrorType.NUM) });
  });
});

describe("POWER - Microsoft Support", () => {
  auditCases([
    ["returns 5 squared", { formula: "=POWER(5,2)", expected: 25 }],
    [
      "raises 98.6 to the power of 3.2",
      { formula: "=POWER(98.6,3.2)", expected: sourceApprox("2401077.222", 3) },
    ],
    [
      "raises 4 to the power of 5/4",
      { formula: "=POWER(4,5/4)", expected: sourceApprox("5.656854249") },
    ],
    [
      "returns #NUM! for a negative base raised to a fractional exponent",
      { formula: "=POWER(-1,0.5)", expected: err(ErrorType.NUM) },
    ],
    [
      "returns #NUM! for numeric overflow",
      { formula: "=POWER(10,400)", expected: err(ErrorType.NUM) },
    ],
  ]);
});

describe("TRUNC - Microsoft Support", () => {
  auditCases([
    ["truncates 8.9 to 8", { formula: "=TRUNC(8.9)", expected: 8 }],
    ["truncates -8.9 to -8", { formula: "=TRUNC(-8.9)", expected: -8 }],
    ["truncates 0.45 to 0", { formula: "=TRUNC(0.45)", expected: 0 }],
  ]);
});

describe("QUOTIENT - Microsoft Support", () => {
  auditCases([
    ["returns the integer portion of 5/2", { formula: "=QUOTIENT(5, 2)", expected: 2 }],
    ["returns the integer portion of 4.5/3.1", { formula: "=QUOTIENT(4.5, 3.1)", expected: 1 }],
    ["returns the integer portion of -10/3", { formula: "=QUOTIENT(-10, 3)", expected: -3 }],
    [
      "returns #DIV/0! when denominator is zero",
      { formula: "=QUOTIENT(5,0)", expected: err(ErrorType.DIV0) },
    ],
  ]);
});
