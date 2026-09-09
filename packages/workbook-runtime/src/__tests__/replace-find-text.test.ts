import { expect, it } from "vitest";
import { replaceSpreadsheetFindText } from "@msheet/workbook";
import { replaceFindText } from "../replace-find-text";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
it("matches legacy leftmost greedy wildcard replacements and literal replacement strings", () => {
  const queries = ["a", "*a?", "a*b*c", "~*", "~?", "~~", "~x", "*", "?", "K", "σ", "😀?", "a*", "*a", "a?a"];
  const texts = ["", "abc", "A\nBc", "*", "?", "~", "~x", "aaaabbbbc", "K", "ς", "😀x", "ababa", "abcabc"];
  for (const query of queries) for (const text of texts) for (const matchCase of [false, true])
    for (const matchEntireCell of [false, true]) for (const replaceAllOccurrences of [false, true]) {
      const options = {matchCase, matchEntireCell, replaceAllOccurrences};
      expect(replaceFindText(text, query, "$&$1", options, budget()), `${query}/${text}/${JSON.stringify(options)}`)
        .toEqual(replaceSpreadsheetFindText(text, query, "$&$1", options));
    }
});
it("bounds wildcard and replacement expansion work and preserves no-op counts", () => {
  expect(replaceFindText("abc", "a", "a", {}, budget())).toEqual({text: "abc", count: 0});
  expect(() => replaceFindText("a".repeat(10000), "a*".repeat(30) + "b", "x", {}, budget({maxExpressionSteps: 11000}))).toThrow("maxExpressionSteps");
  expect(() => replaceFindText("aaa", "a", "x".repeat(100), {replaceAllOccurrences: true}, budget({maxMaterializedCells: 60}))).toThrow("maxMaterializedCells");
});
