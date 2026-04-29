import { describe, it, expect } from "vitest";
// @ts-expect-error node:fs is provided by the runtime; @types/node is not in the src tsconfig.
import { readFileSync } from "node:fs";
// @ts-expect-error node:path is provided by the runtime; @types/node is not in the src tsconfig.
import { join, dirname } from "node:path";
// @ts-expect-error node:url is provided by the runtime; @types/node is not in the src tsconfig.
import { fileURLToPath } from "node:url";

const __dirname = dirname(fileURLToPath(import.meta.url));
const docsDir = join(__dirname, "../../../../../../../docs/formula-function-conformity-audit");
const functionGroupTestsDir = join(__dirname, "function-groups");

const batches: Array<{ doc: string; test: string }> = [
  { doc: "batch-1-aggregates.md", test: "aggregates.test.ts" },
  { doc: "batch-2-conversion-date.md", test: "conversion-and-date.test.ts" },
  { doc: "batch-3-information-logical.md", test: "information-and-logical.test.ts" },
  { doc: "batch-4-text.md", test: "text.test.ts" },
  { doc: "batch-5-lookup-arrays.md", test: "lookup-and-arrays.test.ts" },
  { doc: "batch-6-lookup-match.md", test: "lookup-and-match.test.ts" },
  { doc: "batch-7-math-trig-unary.md", test: "math-trig-and-unary.test.ts" },
  { doc: "batch-8-math-rounding-combinatorics.md", test: "math-rounding-and-combinatorics.test.ts" },
  { doc: "batch-9-math-core.md", test: "math-core.test.ts" },
  { doc: "batch-10-engineering-base-conversion.md", test: "engineering-base-conversion.test.ts" },
  { doc: "batch-11-engineering-bitwise-step.md", test: "engineering-bitwise-and-step.test.ts" },
  { doc: "batch-12-statistics-core.md", test: "statistics-core.test.ts" },
  { doc: "batch-13-formatting.md", test: "formatting.test.ts" },
  { doc: "batch-14-statistics-regression.md", test: "statistics-regression.test.ts" },
  { doc: "batch-15-statistics-descriptive.md", test: "statistics-descriptive.test.ts" },
  { doc: "batch-16-statistics-percentiles.md", test: "statistics-percentiles.test.ts" },
  { doc: "batch-17-math-special.md", test: "math-special.test.ts" },
  { doc: "batch-18-financial-foundations.md", test: "financial-foundations.test.ts" },
  { doc: "batch-19-lookup-formula-text.md", test: "lookup-and-match.test.ts" },
  { doc: "batch-20-financial-tvm-follow-ons.md", test: "financial-tvm-follow-ons.test.ts" },
  { doc: "batch-21-array-reducers.md", test: "array-reducers.test.ts" },
  { doc: "batch-22-engineering-convert.md", test: "engineering-convert.test.ts" },
  { doc: "batch-23-engineering-complex-core.md", test: "engineering-complex-core.test.ts" },
  { doc: "batch-24-matrix-algebra.md", test: "matrix-algebra.test.ts" },
  { doc: "batch-25-financial-depreciation.md", test: "financial-depreciation.test.ts" },
  { doc: "batch-26-engineering-complex-advanced.md", test: "engineering-complex-core.test.ts" },
  { doc: "batch-27-engineering-bessel.md", test: "engineering-bessel.test.ts" },
  { doc: "batch-28-text-regex.md", test: "text.test.ts" },
  { doc: "batch-29-database.md", test: "database.test.ts" },
  { doc: "batch-30-statistics-trend.md", test: "statistics-regression.test.ts" },
  { doc: "batch-31-statistics-distributions-core.md", test: "statistics-distributions-core.test.ts" },
  { doc: "batch-32-financial-discount-treasury.md", test: "financial-discount-treasury.test.ts" },
  { doc: "batch-33-statistics-easy.md", test: "statistics-easy.test.ts" },
  { doc: "batch-34-financial-iterative-cashflow.md", test: "financial-iterative-cashflow.test.ts" },
  { doc: "batch-35-statistics-beta-gamma.md", test: "statistics-beta-gamma.test.ts" },
  { doc: "batch-36-financial-coupon-schedule-duration.md", test: "financial-coupon-schedule-duration.test.ts" },
  { doc: "batch-37-statistics-chi-f.md", test: "statistics-chi-f.test.ts" },
  { doc: "batch-38-statistics-t-lognorm-discrete.md", test: "statistics-t-lognorm-discrete.test.ts" },
  { doc: "batch-39-financial-pricing-accrual-odd-coupon.md", test: "financial-pricing-accrual-odd-coupon.test.ts" },
];

function stripBackticks(s: string): string {
  return s.replace(/`/g, "").trim();
}

function isSeparatorRow(cells: string[]): boolean {
  return cells.every((c) => /^:?-{2,}:?$/.test(c.trim()));
}

function parseFunctionNames(markdown: string): string[] {
  const lines = markdown.split(/\r?\n/);
  const names: string[] = [];
  let sawHeader = false;
  for (const line of lines) {
    const trimmed = line.trim();
    if (!trimmed.startsWith("|")) continue;
    // Split pipe-delimited row and drop the leading/trailing empty chunks.
    const cells = trimmed.split("|").slice(1, -1).map((c) => c.trim());
    if (cells.length < 2) continue;
    if (isSeparatorRow(cells)) continue;
    if (!sawHeader) {
      // First table line is the header; skip it.
      sawHeader = true;
      continue;
    }
    const nameCell = stripBackticks(cells[0]);
    if (!nameCell || nameCell.includes("—")) continue;
    // Only accept plausible function-name tokens (letters, digits, dots).
    if (!/^[A-Z][A-Z0-9._]*$/i.test(nameCell)) continue;
    names.push(nameCell);
  }
  return names;
}

function mentions(testSource: string, fnName: string): boolean {
  // Match fnName followed by "(", '"', or "=" — tolerant of whitespace.
  const escaped = fnName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
  const re = new RegExp(`\\b${escaped}\\s*[("=]`);
  return re.test(testSource);
}

describe("conformity audit coverage gate", () => {
  for (const { doc, test } of batches) {
    it(`${doc} functions all appear in ${test}`, () => {
      const docPath = join(docsDir, doc);
      const testPath = join(functionGroupTestsDir, test);
      const md = readFileSync(docPath, "utf8");
      const src = readFileSync(testPath, "utf8");
      const fnNames = parseFunctionNames(md);
      const missing = fnNames.filter((name) => !mentions(src, name));
      expect(
        missing,
        `Batch ${doc}: functions listed in doc but not mentioned in ${test}: ${missing.join(", ")}`,
      ).toEqual([]);
    });
  }
});

describe("conformity audit coverage gate — parser invariants", () => {
  it("parseFunctionNames includes rows whose impl cell says 'Not implemented'", () => {
    // This verifies that the coverage gate enforces doc/test drift for
    // documented-but-not-implemented functions, not just implemented ones.
    // If 'Not implemented' rows were silently excluded, the gate would not
    // catch the case where a function is removed from the test file.
    const notImplementedDoc = `
| Function | Impl | Excel Source | Status |
| --- | --- | --- | --- |
| MYFUNC | Not implemented | [MS](https://example.com) | Diverges |
| REALFUNC | someImpl | [MS](https://example.com) | Aligned |
`;
    const names = parseFunctionNames(notImplementedDoc);
    expect(names).toContain("MYFUNC");
    expect(names).toContain("REALFUNC");
  });

  it("parseFunctionNames skips separator and header rows", () => {
    const doc = `
| Function | Impl | Status |
| --- | --- | --- |
| SOMEFUNC | impl | Aligned |
`;
    const names = parseFunctionNames(doc);
    expect(names).toEqual(["SOMEFUNC"]);
  });

  it("parseFunctionNames skips rows with em-dash placeholders in the name cell", () => {
    const doc = `
| Function | Impl | Status |
| --- | --- | --- |
| VALID | impl | Aligned |
| — | placeholder | N/A |
`;
    const names = parseFunctionNames(doc);
    expect(names).toEqual(["VALID"]);
  });

  it("mentions detects a function name appearing in a formula string", () => {
    const src = `it("test", () => runAuditCase({ formula: "=TEXTJOIN(\\",\\",TRUE,\\"a\\")", expected: "a" }));`;
    expect(mentions(src, "TEXTJOIN")).toBe(true);
    expect(mentions(src, "MISSINGFUNC")).toBe(false);
  });
});
