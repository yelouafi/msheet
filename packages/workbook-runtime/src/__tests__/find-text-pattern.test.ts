import { expect, it } from "vitest";
import { createFindTextPattern } from "../find-text-pattern";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
it("matches wildcard, escape, case and Unicode semantics without backtracking", () => {
  const queries = ["a", "*a?", "a*b*c", "~*", "~?", "~~", "~x", "*", "?", "K", "σ", "[a]", "😀?"];
  const texts = ["", "abc", "A\nBc", "*", "?", "~", "~x", "aaaabbbbc", "K", "ς", "[a]", "😀x"];
  const escape = (text: string) => text.replace(/[\\^$.*+?()[\]{}|]/g, "\\$&");
  for (const query of queries) for (const text of texts) for (const matchCase of [false, true]) for (const entire of [false, true]) {
    let pattern = "";
    for (let i = 0; i < query.length; i++) {
      const char = query[i];
      if (char === "~" && ["~", "*", "?"].includes(query[i + 1])) pattern += escape(query[++i]);
      else pattern += char === "*" ? "[\\s\\S]*" : char === "?" ? "[\\s\\S]" : escape(char);
    }
    const expected = new RegExp(entire ? `^${pattern}$` : pattern, matchCase ? "u" : "iu").test(text);
    expect(createFindTextPattern(query, matchCase, entire, budget())(text), `${query}/${text}/${matchCase}/${entire}`).toBe(expected);
  }
});
it("rejects adversarial wildcard work through the shared budget", () => {
  const match = createFindTextPattern("a*".repeat(30) + "b", false, true, budget({maxExpressionSteps: 2000}));
  expect(() => match("a".repeat(10000))).toThrow("maxExpressionSteps");
  expect(createFindTextPattern("", false, false, budget())("anything")).toBe(false);
});
