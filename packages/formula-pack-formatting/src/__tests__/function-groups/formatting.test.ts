import { describe, it } from "vitest";
import { runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 13 formatting (planned / TDD north star)", () => {
  describe("TEXT", () => {
    runCases([
      [
        "formats a date serial using the requested pattern",
        {
          formula: '=TEXT(44927,"yyyy-mm-dd")',
          expected: "2023-01-01",
        },
      ],
    ]);
  });

  describe("DOLLAR", () => {
    runCases([
      [
        "returns an en-US currency string by default",
        {
          formula: "=DOLLAR(1234.567)",
          expected: "$1,234.57",
        },
      ],
      [
        "uses parentheses for negative currency text",
        {
          formula: "=DOLLAR(-1234.567,2)",
          expected: "($1,234.57)",
        },
      ],
    ]);
  });

  describe("FIXED", () => {
    runCases([
      [
        "rounds and includes grouping separators by default",
        {
          formula: "=FIXED(1234.567,1)",
          expected: "1,234.6",
        },
      ],
      [
        "allows default decimals before no_commas",
        {
          formula: "=FIXED(1234.567,,TRUE)",
          expected: "1234.57",
        },
      ],
    ]);
  });
});

it("TEXT receives Excel format escapes after formula string decoding", () => {
  runAuditCase({formula: '=TEXT(5,"\\""0")', expected: '"5'});
  runAuditCase({formula: '=TEXT(5,"0\\\\")', expected: '5\\'});
});
