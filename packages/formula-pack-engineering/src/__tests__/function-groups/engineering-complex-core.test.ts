import { describe, it } from "vitest";
import { approx, ErrorType, err, matrix, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 23 engineering complex core (planned / TDD north star)", () => {
  runCases([
    [
      "COMPLEX constructs a complex text literal with the default i suffix",
      {
        formula: "=COMPLEX(3,4)",
        expected: "3+4i",
      },
    ],
    [
      "COMPLEX supports the j suffix when requested explicitly",
      {
        formula: '=COMPLEX(3,4,"j")',
        expected: "3+4j",
      },
    ],
    [
      "IMREAL extracts the real component",
      {
        formula: '=IMREAL("3+4i")',
        expected: 3,
      },
    ],
    [
      "IMAGINARY extracts the imaginary component",
      {
        formula: '=IMAGINARY("3+4i")',
        expected: 4,
      },
    ],
    [
      "IMABS returns the modulus of the complex number",
      {
        formula: '=IMABS("5+12i")',
        expected: 13,
      },
    ],
    [
      "IMARGUMENT returns the principal argument in radians",
      {
        formula: '=IMARGUMENT("-1")',
        expected: approx(Math.PI, 9),
      },
    ],
    [
      "IMCONJUGATE negates the imaginary component",
      {
        formula: '=IMCONJUGATE("3+4i")',
        expected: "3-4i",
      },
    ],
    [
      "IMSUM returns the sum of two complex numbers",
      {
        formula: '=IMSUM("3+4i","5-2i")',
        expected: "8+2i",
      },
    ],
    [
      "IMSUB returns the difference of two complex numbers",
      {
        formula: '=IMSUB("3+4i","5-2i")',
        expected: "-2+6i",
      },
    ],
    [
      "IMSUM rejects mixed suffix families in the same call",
      {
        formula: '=IMSUM("3+4i","5-2j")',
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "COMPLEX rejects a logical real_num argument with #VALUE!",
      {
        formula: "=COMPLEX(TRUE,4)",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "COMPLEX rejects a logical i_num argument with #VALUE!",
      {
        formula: "=COMPLEX(3,TRUE)",
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "IMCOS evaluates the cosine of a real zero input",
      {
        formula: '=IMREAL(IMCOS("0"))',
        expected: 1,
      },
    ],
    [
      "IMCOSH evaluates the hyperbolic cosine of a real zero input",
      {
        formula: '=IMREAL(IMCOSH("0"))',
        expected: 1,
      },
    ],
    [
      "IMCOT returns the cotangent for a real argument",
      {
        formula: "=IMREAL(IMCOT(COMPLEX(PI()/4,0)))",
        expected: approx(1, 8),
      },
    ],
    [
      "IMCOTH returns the hyperbolic cotangent for a purely imaginary argument",
      {
        formula: "=IMAGINARY(IMCOTH(COMPLEX(0,PI()/4)))",
        expected: approx(-1, 8),
      },
    ],
    [
      "IMCSC returns the cosecant for a real argument",
      {
        formula: "=IMREAL(IMCSC(COMPLEX(PI()/2,0)))",
        expected: approx(1, 8),
      },
    ],
    [
      "IMCSCH returns the hyperbolic cosecant for a purely imaginary argument",
      {
        formula: "=IMAGINARY(IMCSCH(COMPLEX(0,PI()/2)))",
        expected: approx(-1, 8),
      },
    ],
    [
      "IMDIV divides one complex number by another",
      {
        formula: '=IMDIV("1+i","1+i")',
        expected: "1",
      },
    ],
    [
      "IMEXP returns e raised to a complex power",
      {
        formula: '=IMREAL(IMEXP("0"))',
        expected: 1,
      },
    ],
    [
      "IMLN returns the complex natural logarithm",
      {
        formula: '=IMREAL(IMLN("1"))',
        expected: 0,
      },
    ],
    [
      "IMLOG10 returns the complex base-10 logarithm",
      {
        formula: '=IMREAL(IMLOG10("1"))',
        expected: 0,
      },
    ],
    [
      "IMLOG2 returns the complex base-2 logarithm",
      {
        formula: '=IMREAL(IMLOG2("1"))',
        expected: 0,
      },
    ],
    [
      "IMPOWER raises a complex number to a power",
      {
        formula: '=IMREAL(IMPOWER("i",2))',
        expected: approx(-1, 8),
      },
    ],
    [
      "IMPRODUCT multiplies complex arguments together",
      {
        formula: '=IMPRODUCT("2","3+4i")',
        expected: "6+8i",
      },
    ],
    [
      "IMSEC returns the secant for a real argument",
      {
        formula: '=IMREAL(IMSEC("0"))',
        expected: 1,
      },
    ],
    [
      "IMSECH returns the hyperbolic secant for a real argument",
      {
        formula: '=IMREAL(IMSECH("0"))',
        expected: 1,
      },
    ],
    [
      "IMSIN returns the sine for a real argument",
      {
        formula: '=IMREAL(IMSIN("0"))',
        expected: 0,
      },
    ],
    [
      "IMSINH returns the hyperbolic sine for a real argument",
      {
        formula: '=IMREAL(IMSINH("0"))',
        expected: 0,
      },
    ],
    [
      "IMSQRT returns the principal square root",
      {
        formula: '=IMSQRT("-1")',
        expected: "i",
      },
    ],
    [
      "IMTAN returns the tangent for a real argument",
      {
        formula: '=IMREAL(IMTAN("0"))',
        expected: 0,
      },
    ],
    [
      "IMTANH returns the hyperbolic tangent for a real argument",
      {
        formula: '=IMREAL(IMTANH("0"))',
        expected: 0,
      },
    ],
    [
      "IMEXP rejects an invalid complex literal with #NUM!",
      {
        formula: '=IMEXP("not-complex")',
        expected: err(ErrorType.NUM),
      },
    ],
  ]);
});

describe("conformity audit: batch 26 engineering complex advanced", () => {
  runCases([
    // -------------------------------------------------------------------------
    // IMEXP
    // -------------------------------------------------------------------------
    [
      "IMEXP at a purely imaginary π input yields cos(π) on the real axis",
      {
        formula: '=IMREAL(IMEXP(COMPLEX(0,PI())))',
        expected: approx(-1, 9),
      },
    ],
    [
      "IMEXP preserves the j suffix from its input",
      {
        formula: '=IMEXP("j")',
        expected: "0.5403023058681398+0.8414709848078965j",
      },
    ],
    [
      "IMEXP accepts a raw number by coercion and treats it as purely real",
      {
        formula: "=IMREAL(IMEXP(0))",
        expected: 1,
      },
    ],

    // -------------------------------------------------------------------------
    // IMLN / IMLOG10 / IMLOG2 — principal value behaviour
    // -------------------------------------------------------------------------
    [
      "IMLN of zero returns #NUM! because ln(0) is undefined",
      {
        formula: '=IMLN("0")',
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IMLN of -1 returns the principal-value angle i·π",
      {
        formula: '=IMAGINARY(IMLN("-1"))',
        expected: approx(Math.PI, 9),
      },
    ],
    [
      "IMLN of i returns the principal-value angle i·π/2",
      {
        formula: '=IMAGINARY(IMLN("i"))',
        expected: approx(Math.PI / 2, 9),
      },
    ],
    [
      "IMLOG10 of 10 returns 1 on the real axis",
      {
        formula: '=IMREAL(IMLOG10("10"))',
        expected: approx(1, 9),
      },
    ],
    [
      "IMLOG2 of 8 returns 3 on the real axis",
      {
        formula: '=IMREAL(IMLOG2("8"))',
        expected: approx(3, 9),
      },
    ],
    [
      "IMLN rejects an invalid complex literal with #NUM!",
      {
        formula: '=IMLN("garbage")',
        expected: err(ErrorType.NUM),
      },
    ],

    // -------------------------------------------------------------------------
    // IMSQRT
    // -------------------------------------------------------------------------
    [
      "IMSQRT of i returns (1+i)/sqrt(2) on the principal branch",
      {
        formula: '=IMREAL(IMSQRT("i"))',
        expected: approx(Math.SQRT1_2, 9),
      },
    ],
    [
      "IMSQRT of a positive real number collapses to the positive real root",
      {
        formula: '=IMSQRT("4")',
        expected: "2",
      },
    ],
    [
      "IMSQRT of zero returns zero",
      {
        formula: '=IMSQRT("0")',
        expected: "0",
      },
    ],
    [
      "IMSQRT coerces a numeric argument via parseComplex",
      {
        formula: "=IMREAL(IMSQRT(9))",
        expected: 3,
      },
    ],

    // -------------------------------------------------------------------------
    // IMPOWER
    // -------------------------------------------------------------------------
    [
      "IMPOWER raises a non-trivial complex number to an integer power",
      {
        formula: '=IMREAL(IMPOWER("2+3i",2))',
        expected: approx(-5, 8),
      },
    ],
    [
      "IMPOWER with a zero base and a negative exponent returns #NUM!",
      {
        formula: '=IMPOWER("0",-1)',
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IMPOWER with a zero base and a zero exponent returns #NUM!",
      {
        formula: '=IMPOWER("0",0)',
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IMPOWER accepts a numeric first argument via coercion",
      {
        formula: "=IMREAL(IMPOWER(2,3))",
        expected: approx(8, 8),
      },
    ],

    // -------------------------------------------------------------------------
    // IMDIV
    // -------------------------------------------------------------------------
    [
      "IMDIV divides a complex numerator by a complex denominator",
      {
        formula: '=IMDIV("1+2i","3+4i")',
        expected: "0.44+0.08i",
      },
    ],
    [
      "IMDIV returns #NUM! when the divisor is zero",
      {
        formula: '=IMDIV("1+2i","0")',
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IMDIV rejects mixed i / j suffix families with #VALUE!",
      {
        formula: '=IMDIV("1+2i","1+2j")',
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "IMDIV preserves the j suffix when both inputs use j",
      {
        formula: '=IMDIV("1+2j","1+2j")',
        expected: "1",
      },
    ],

    // -------------------------------------------------------------------------
    // IMPRODUCT
    // -------------------------------------------------------------------------
    [
      "IMPRODUCT accepts a single complex argument",
      {
        formula: '=IMPRODUCT("3+4i")',
        expected: "3+4i",
      },
    ],
    [
      "IMPRODUCT multiplies three complex arguments in order",
      {
        formula: '=IMPRODUCT("1+i","1+i","1+i")',
        expected: "-2+2i",
      },
    ],
    [
      "IMPRODUCT rejects mixed i / j suffixes among complex operands with #VALUE!",
      {
        formula: '=IMPRODUCT("1+i","2-3j")',
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "IMPRODUCT treats a blank cell reference as zero",
      {
        formula: "=IMPRODUCT(A1,\"2+3i\")",
        expected: "0",
      },
    ],

    // -------------------------------------------------------------------------
    // IMSIN / IMCOS / IMTAN — non-trivial complex arguments
    // -------------------------------------------------------------------------
    [
      "IMSIN at a purely imaginary i argument matches i·sinh(1)",
      {
        formula: '=IMAGINARY(IMSIN("i"))',
        expected: approx(Math.sinh(1), 9),
      },
    ],
    [
      "IMCOS at a purely imaginary i argument matches cosh(1)",
      {
        formula: '=IMREAL(IMCOS("i"))',
        expected: approx(Math.cosh(1), 9),
      },
    ],
    [
      "IMTAN returns 1 at the real-axis argument π/4",
      {
        formula: "=IMREAL(IMTAN(COMPLEX(PI()/4,0)))",
        expected: approx(1, 8),
      },
    ],

    // -------------------------------------------------------------------------
    // Pole / singular behaviour
    // -------------------------------------------------------------------------
    [
      "IMCOT at zero returns #NUM! (sin(0) = 0, division by zero)",
      {
        formula: '=IMCOT("0")',
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IMCSC at zero returns #NUM! (1 / sin(0))",
      {
        formula: '=IMCSC("0")',
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IMSEC evaluates at zero and returns 1 on the real axis",
      {
        formula: '=IMREAL(IMSEC("0"))',
        expected: 1,
      },
    ],
    [
      "IMCSCH at zero returns #NUM! (1 / sinh(0))",
      {
        formula: '=IMCSCH("0")',
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "IMCOTH at zero returns #NUM! (1 / sinh(0))",
      {
        formula: '=IMCOTH("0")',
        expected: err(ErrorType.NUM),
      },
    ],

    // -------------------------------------------------------------------------
    // Hyperbolic identities
    // -------------------------------------------------------------------------
    [
      "IMSINH at a non-trivial real argument matches sinh",
      {
        formula: '=IMREAL(IMSINH("1"))',
        expected: approx(Math.sinh(1), 9),
      },
    ],
    [
      "IMCOSH at a non-trivial real argument matches cosh",
      {
        formula: '=IMREAL(IMCOSH("1"))',
        expected: approx(Math.cosh(1), 9),
      },
    ],
    [
      "IMTANH at a non-trivial real argument matches tanh",
      {
        formula: '=IMREAL(IMTANH("1"))',
        expected: approx(Math.tanh(1), 9),
      },
    ],
    [
      "IMSECH at a non-trivial real argument matches sech",
      {
        formula: '=IMREAL(IMSECH("1"))',
        expected: approx(1 / Math.cosh(1), 9),
      },
    ],

    // -------------------------------------------------------------------------
    // Suffix + coercion edge cases
    // -------------------------------------------------------------------------
    [
      "IMSIN accepts a lowercase j suffix and preserves it on output",
      {
        formula: '=IMSIN("0j")',
        expected: "0",
      },
    ],
    [
      "IMLN of j returns an imaginary component of π/2 on the j suffix family",
      {
        formula: '=IMAGINARY(IMLN("j"))',
        expected: approx(Math.PI / 2, 9),
      },
    ],
    [
      "IMCOS rejects uppercase I / J as an invalid complex literal",
      {
        formula: '=IMCOS("3+4I")',
        expected: err(ErrorType.NUM),
      },
    ],

    // -------------------------------------------------------------------------
    // Element-wise same-shape array lifting
    // -------------------------------------------------------------------------
    [
      "IMSQRT lifts element-wise over a 1x3 array of complex literals",
      {
        formula: '=IMSQRT({"4","9","-1"})',
        expected: matrix([["2", "3", "i"]]),
      },
    ],
    [
      "IMDIV lifts element-wise over two 1x2 arrays of complex literals",
      {
        formula: '=IMDIV({"6","8"},{"2","4"})',
        expected: matrix([["3", "2"]]),
      },
    ],
  ]);
});
