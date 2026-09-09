import {expect, it} from "vitest";
import type {ConditionalFormatRule} from "@msheet/core/types";
import {prepareConditionalFormatClear} from "../features/conditional-format-clear";
import {ownData} from "../internal/owned-data";
import {CalculationLimitError, createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const a1 = {row: 0, col: 0}, e5 = {row: 4, col: 4}, range = (start: typeof a1) => ({start, end: start});
const rule = (formula = "=A1", anchor = a1) => ownData<ConditionalFormatRule>({id: "threshold", priority: 3, ranges: [range(a1), range(e5)], formulaAnchor: anchor,
  condition: {type: "dataBar", color: "#4f86f7", min: {type: "formula", value: {kind: "formula", formula}}, max: {type: "formula", value: {kind: "formula", formula: "=$B$1"}}}, format: {}});
const budget = () => createCalculationBudget(resolveCalculationLimits()), grid = {rows: 8, cols: 8};
it("rebases relative threshold references while retaining absolute and deleted references", () => {
  for (const [formula, expected] of [["=A1+$B1+C$2+#REF!", "=E5+$B5+G$2+#REF!"], ["=$A$1", "=$A$1"]]) {
    const original = rule(formula), before = JSON.stringify(original);
    const next = prepareConditionalFormatClear([original], [range(a1)], grid, budget());
    expect(next[0]).toMatchObject({id: "threshold", priority: 3, formulaAnchor: e5, ranges: [range(e5)],
      condition: {min: {value: {formula: expected}}, max: {value: {formula: "=$B$1"}}}});
    expect(JSON.stringify(original)).toBe(before);
  }
});
it("keeps a covered threshold anchor and its expressions unchanged", () => {
  const original = rule("=A1", e5), next = prepareConditionalFormatClear([original], [range(a1)], grid, budget());
  expect(next[0]).toMatchObject({formulaAnchor: e5, ranges: [range(e5)], condition: original.condition});
});
it("charges threshold translation before publishing any rebased result", () => {
  const original = rule(), before = JSON.stringify(original);
  expect(() => prepareConditionalFormatClear([original], [range(a1)], grid,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow(CalculationLimitError);
  expect(JSON.stringify(original)).toBe(before);
});
