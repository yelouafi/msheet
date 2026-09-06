import { expect, it } from "vitest";
import type { ConditionalFormatRule } from "@msheet/core/types";
import { prepareConditionalFormatRemoval } from "../features/conditional-format-removal";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const rules = ownData(["first", "second"].map((id, priority): ConditionalFormatRule => ({
  id, priority, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
  condition: {type: "formula", formula: "=1=1"}, format: {bold: true},
})));
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("preserves untouched rule identity, priority and coverage", () => {
  const result = prepareConditionalFormatRemoval(rules, ["first"], budget());
  expect(result).toEqual([rules[1]]);
  expect(result[0]).toBe(rules[1]);
  expect(rules).toHaveLength(2);
  expect(prepareConditionalFormatRemoval(rules, [], budget())).toBe(rules);
});

it.each([null, [""], [1], ["first", "missing"]])("rejects invalid removal input %j before changing rules", input => {
  expect(() => prepareConditionalFormatRemoval(rules, input as unknown as string[], budget())).toThrow(TypeError);
  expect(rules.map(rule => rule.id)).toEqual(["first", "second"]);
});

it("reserves removal collections before allocating the result", () => {
  const limited = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1}));
  expect(() => prepareConditionalFormatRemoval(rules, ["first"], limited)).toThrow("maxMaterializedCells");
  expect(rules).toHaveLength(2);
});
