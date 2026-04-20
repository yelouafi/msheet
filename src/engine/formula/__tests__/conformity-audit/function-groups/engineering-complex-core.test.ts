import { describe, it } from "vitest";
import { approx, ErrorType, err, runAuditCase, type AuditFormulaCase } from "../harness";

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
  ]);
});
