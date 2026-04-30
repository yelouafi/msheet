import { describe, it } from "vitest";
import { approx, runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 17 math special functions (planned / TDD north star)", () => {
  runCases([
    [
      "ERF returns the Gaussian error function over an interval",
      {
        formula: "=ERF(0,1)",
        expected: approx(0.842700793, 9),
      },
    ],
    [
      "ERF.PRECISE returns the Gaussian error function from 0 to x",
      {
        formula: "=ERF.PRECISE(1)",
        expected: approx(0.842700793, 9),
      },
    ],
    [
      "ERFC returns the complementary error function",
      {
        formula: "=ERFC(1)",
        expected: approx(0.157299207, 9),
      },
    ],
    [
      "ERFC.PRECISE returns the complementary error function",
      {
        formula: "=ERFC.PRECISE(1)",
        expected: approx(0.157299207, 9),
      },
    ],
    [
      "GAMMALN returns ln(Gamma(number))",
      {
        formula: "=GAMMALN(5)",
        expected: approx(3.17805383, 8),
      },
    ],
    [
      "GAMMALN.PRECISE returns ln(Gamma(number))",
      {
        formula: "=GAMMALN.PRECISE(5)",
        expected: approx(3.17805383, 8),
      },
    ],
  ]);
});
