import {strict as assert} from "node:assert";
import {renameNamedRangeRefsInFormula, renameNamedRangeQualifierRefsInFormula} from "../src/sheet-names";

// Wide argument lists isolate name lookup from recursive expression depth.
for (const count of [1_000, 5_000, 10_000]) {
  const input = `=SUM(${Array.from({length: count}, () => "Book!Rate").join(",")})`;
  for (const [operation, rewrite, replacement] of [
    ["name", (formula: string) => renameNamedRangeRefsInFormula(formula, "Rate", "Tax"), "Book!Tax"],
    ["qualifier", (formula: string) => renameNamedRangeQualifierRefsInFormula(formula, "Book", "Renamed"), "Renamed!Rate"],
  ] as const) {
    const expected = `=SUM(${Array.from({length: count}, () => replacement).join(",")})`;
    assert.equal(rewrite(input), expected);
    const samples: number[] = [];
    for (let iteration = 0; iteration < 5; iteration++) {
      const start = performance.now();
      const result = rewrite(input);
      samples.push(performance.now() - start);
      assert.equal(result, expected);
    }
    samples.sort((a, b) => a - b);
    console.log(JSON.stringify({operation, references: count, characters: input.length, medianMs: samples[2]}));
  }
}
