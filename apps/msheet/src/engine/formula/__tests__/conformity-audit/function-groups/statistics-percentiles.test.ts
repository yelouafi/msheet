import { describe, it } from "vitest";
import { runAuditCase, type AuditFormulaCase } from "../harness";

type NamedAuditCase = [description: string, spec: AuditFormulaCase];

function runCases(cases: NamedAuditCase[]) {
  cases.forEach(([description, spec]) => {
    it(description, () => runAuditCase(spec));
  });
}

describe("conformity audit: batch 16 statistics percentiles (planned / TDD north star)", () => {
  describe("percentiles", () => {
    runCases([
      [
        "PERCENTILE matches the inclusive percentile contract",
        {
          formula: "=PERCENTILE(A1:A4,0.25)",
          grid: [[1], [2], [3], [4]],
          expected: 1.75,
        },
      ],
      [
        "PERCENTILE.INC interpolates inclusively",
        {
          formula: "=PERCENTILE.INC(A1:A4,0.25)",
          grid: [[1], [2], [3], [4]],
          expected: 1.75,
        },
      ],
      [
        "PERCENTILE.EXC interpolates exclusively",
        {
          formula: "=PERCENTILE.EXC(A1:A4,0.25)",
          grid: [[1], [2], [3], [4]],
          expected: 1.25,
        },
      ],
    ]);
  });

  describe("percent rank", () => {
    runCases([
      [
        "PERCENTRANK matches the inclusive percent-rank contract",
        {
          formula: "=PERCENTRANK(A1:A4,2.5)",
          grid: [[1], [2], [3], [4]],
          expected: 0.5,
        },
      ],
      [
        "PERCENTRANK.INC interpolates inclusive percent rank",
        {
          formula: "=PERCENTRANK.INC(A1:A4,2.5)",
          grid: [[1], [2], [3], [4]],
          expected: 0.5,
        },
      ],
      [
        "PERCENTRANK.EXC interpolates exclusive percent rank",
        {
          formula: "=PERCENTRANK.EXC(A1:A4,2.5)",
          grid: [[1], [2], [3], [4]],
          expected: 0.5,
        },
      ],
    ]);
  });

  describe("quartiles", () => {
    runCases([
      [
        "QUARTILE matches the inclusive quartile contract",
        {
          formula: "=QUARTILE(A1:A4,1)",
          grid: [[1], [2], [3], [4]],
          expected: 1.75,
        },
      ],
      [
        "QUARTILE.INC matches the inclusive quartile contract",
        {
          formula: "=QUARTILE.INC(A1:A4,1)",
          grid: [[1], [2], [3], [4]],
          expected: 1.75,
        },
      ],
      [
        "QUARTILE.EXC matches the exclusive quartile contract",
        {
          formula: "=QUARTILE.EXC(A1:A4,1)",
          grid: [[1], [2], [3], [4]],
          expected: 1.25,
        },
      ],
    ]);
  });
});
