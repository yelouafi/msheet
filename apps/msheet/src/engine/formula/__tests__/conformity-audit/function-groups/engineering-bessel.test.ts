import { describe, it } from "vitest";
import {
  approx,
  ErrorType,
  err,
  runAuditCase,
  type AuditFormulaCase,
} from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: engineering bessel functions (planned / TDD north star)", () => {
  runCases([
    // -----------------------------------------------------------------------
    // BESSELI
    // -----------------------------------------------------------------------
    [
      "BESSELI returns the modified Bessel function of the first kind",
      {
        formula: "=BESSELI(1.5,1)",
        expected: approx(0.981666, 6),
      },
    ],
    [
      "BESSELI returns 1 for the order-zero identity at x = 0",
      {
        formula: "=BESSELI(0,0)",
        expected: 1,
      },
    ],
    [
      "BESSELI truncates a fractional order toward zero",
      {
        formula: "=BESSELI(1.5,1.7)",
        expected: approx(0.981666, 6),
      },
    ],
    [
      "BESSELI rejects a negative order with #NUM!",
      {
        formula: "=BESSELI(1,-1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BESSELI rejects a non-numeric X argument with #VALUE!",
      {
        formula: '=BESSELI("not-a-number",0)',
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "BESSELI rejects a boolean N argument with #VALUE!",
      {
        formula: "=BESSELI(1,TRUE)",
        expected: err(ErrorType.VALUE),
      },
    ],

    // -----------------------------------------------------------------------
    // BESSELJ
    // -----------------------------------------------------------------------
    [
      "BESSELJ returns the Bessel function of the first kind",
      {
        formula: "=BESSELJ(1.9,2)",
        expected: approx(0.329926, 6),
      },
    ],
    [
      "BESSELJ returns 1 for the order-zero identity at x = 0",
      {
        formula: "=BESSELJ(0,0)",
        expected: 1,
      },
    ],
    [
      "BESSELJ truncates a fractional order toward zero",
      {
        formula: "=BESSELJ(2,1.7)",
        expected: approx(0.5767248078, 9),
      },
    ],
    [
      "BESSELJ rejects a negative order with #NUM!",
      {
        formula: "=BESSELJ(2,-1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BESSELJ rejects a non-numeric X argument with #VALUE!",
      {
        formula: '=BESSELJ("xx",0)',
        expected: err(ErrorType.VALUE),
      },
    ],
    [
      "BESSELJ spills element-wise over an array of X values (first cell)",
      {
        formula: "=INDEX(BESSELJ({0,1,2},0),1,1)",
        expected: 1,
      },
    ],
    [
      "BESSELJ spills element-wise over an array of X values (second cell)",
      {
        formula: "=INDEX(BESSELJ({0,1,2},0),1,2)",
        expected: approx(0.7651976866, 9),
      },
    ],
    [
      "BESSELJ spills element-wise over an array of X values (third cell)",
      {
        formula: "=INDEX(BESSELJ({0,1,2},0),1,3)",
        expected: approx(0.2238907791, 9),
      },
    ],

    // -----------------------------------------------------------------------
    // BESSELK
    // -----------------------------------------------------------------------
    [
      "BESSELK returns the modified Bessel function of the second kind",
      {
        formula: "=BESSELK(1.5,1)",
        expected: approx(0.277388, 6),
      },
    ],
    [
      "BESSELK truncates a fractional order toward zero",
      {
        formula: "=BESSELK(1.5,1.4)",
        expected: approx(0.277388, 6),
      },
    ],
    [
      "BESSELK rejects negative orders with #NUM!",
      {
        formula: "=BESSELK(1,-1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BESSELK rejects x = 0 at the singularity with #NUM!",
      {
        formula: "=BESSELK(0,1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BESSELK rejects a non-numeric X argument with #VALUE!",
      {
        formula: '=BESSELK("n/a",0)',
        expected: err(ErrorType.VALUE),
      },
    ],

    // -----------------------------------------------------------------------
    // BESSELY
    // -----------------------------------------------------------------------
    [
      "BESSELY returns the Bessel function of the second kind",
      {
        formula: "=BESSELY(2.5,1)",
        expected: approx(0.145918, 6),
      },
    ],
    [
      "BESSELY truncates a fractional order toward zero",
      {
        formula: "=BESSELY(2.5,1.9)",
        expected: approx(0.145918, 6),
      },
    ],
    [
      "BESSELY rejects non-positive x values at the singularity",
      {
        formula: "=BESSELY(0,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BESSELY rejects negative x values with #NUM!",
      {
        formula: "=BESSELY(-1,0)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BESSELY rejects a negative order with #NUM!",
      {
        formula: "=BESSELY(1,-1)",
        expected: err(ErrorType.NUM),
      },
    ],
    [
      "BESSELY rejects a non-numeric N argument with #VALUE!",
      {
        formula: '=BESSELY(1,"abc")',
        expected: err(ErrorType.VALUE),
      },
    ],
  ]);
});
