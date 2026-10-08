import { expect, it } from "vitest";
import type { ConditionalFormatRule } from "@msheet/core/types";
import { prepareConditionalFormatOrder } from "../features/conditional-format-order";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const rules = ownData(["first", "second"].map((id, priority): ConditionalFormatRule => ({
  id, priority, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 0}}],
  condition: {type: "formula", formula: "=1=1"}, format: {bold: true}, stopIfTrue: true,
})));
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("reorders priority while preserving rule content and an already ordered snapshot", () => {
  expect(prepareConditionalFormatOrder(rules, ["first", "second"], budget())).toBe(rules);
  const ordered = prepareConditionalFormatOrder(rules, ["second", "first"], budget());
  expect(ordered).toEqual([{...rules[1], priority: 0}, {...rules[0], priority: 1}]);
  expect(ordered[0].ranges).toBe(rules[1].ranges);
  expect(rules.map(rule => rule.priority)).toEqual([0, 1]);
});

it.each([null, [], ["first"], ["first", "first"], ["first", "missing"], ["first", 2]])("rejects invalid complete order %j", input => {
  expect(() => prepareConditionalFormatOrder(rules, input as unknown as string[], budget())).toThrow(TypeError);
});

it("rejects order allocation before publishing a result", () => {
  expect(() => prepareConditionalFormatOrder(rules, ["second", "first"],
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("maxMaterializedCells");
});
