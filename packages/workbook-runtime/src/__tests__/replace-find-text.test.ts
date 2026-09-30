import { expect, it, vi } from "vitest";
import oracle from "./fixtures/legacy-replacement-oracle.json";
vi.mock("@msheet/workbook", () => {throw Error("Current replacement tests must not load the old engine.");});
import { replaceFindText } from "../replace-find-text";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
it("matches legacy leftmost greedy wildcard replacements and literal replacement strings", () => {
  const queries = ["a", "*a?", "a*b*c", "~*", "~?", "~~", "~x", "*", "?", "K", "σ", "😀?", "a*", "*a", "a?a"];
  const texts = ["", "abc", "A\nBc", "*", "?", "~", "~x", "aaaabbbbc", "K", "ς", "😀x", "ababa", "abcabc"];
  let cursor = 0;
  expect(oracle).toHaveLength(1560);
  for (const query of queries) for (const text of texts) for (const matchCase of [false, true])
    for (const matchEntireCell of [false, true]) for (const replaceAllOccurrences of [false, true]) {
      const options = {matchCase, matchEntireCell, replaceAllOccurrences};
      const reference = oracle[cursor++];
      expect({query: reference.query, text: reference.text, options: reference.options}).toEqual({query, text, options});
      expect(replaceFindText(text, query, "$&$1", options, budget()), `${query}/${text}/${JSON.stringify(options)}`)
        .toEqual(reference.result);
    }
  expect(cursor).toBe(oracle.length);
});
it("bounds wildcard and replacement expansion work and preserves no-op counts", () => {
  expect(replaceFindText("abc", "a", "a", {}, budget())).toEqual({text: "abc", count: 0});
  expect(() => replaceFindText("a".repeat(10000), "a*".repeat(30) + "b", "x", {}, budget({maxExpressionSteps: 11000}))).toThrow("maxExpressionSteps");
  expect(() => replaceFindText("aaa", "a", "x".repeat(100), {replaceAllOccurrences: true}, budget({maxMaterializedCells: 60}))).toThrow("maxMaterializedCells");
});
