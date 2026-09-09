import {expect, it} from "vitest";
import {copyRangeRules} from "../features/copy-range-rules";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = {start: {row: 0, col: 0}, end: {row: 2, col: 0}};
const bounds = {topLeft: range.start, bottomRight: {row: 1, col: 0}};
const start = {row: 1, col: 0};
const sheet = ownData({id: "s", name: "Sheet", rows: 20, cols: 20,
  dataValidationRules: [{id: "v", ranges: [range], allowBlank: true, invalidBehavior: "reject" as const,
    condition: {kind: "number" as const, mode: "decimal" as const, operator: "greaterThan" as const, operand: {kind: "literal" as const, value: 0}}}],
  conditionalFormats: [{id: "cf", ranges: [range], priority: 2, stopIfTrue: true,
    condition: {type: "formula" as const, formula: "=A1>0"}, format: {bold: true}}],
});
it("copies overlapping source rules from the original snapshot and shares one provisional ID sequence", () => {
  const copied = copyRangeRules(sheet, sheet, bounds, start, 10, ["v", "cf"], budget());
  expect(copied.nextRule).toBe(12);
  expect(copied.dataValidationRules.map(rule => rule.id)).toEqual(["v", "rule-10"]);
  expect(copied.conditionalFormats.map(rule => rule.id)).toEqual(["cf", "rule-11"]);
  for (const rules of [copied.dataValidationRules, copied.conditionalFormats]) {
    expect(rules[0].ranges).toEqual([{start: range.start, end: range.start}]);
    expect(rules[1].ranges).toEqual([{start, end: range.end}]);
  }
  expect(sheet.dataValidationRules[0].ranges).toEqual([range]);
  expect(copied.conditionalFormats[1]).toMatchObject({priority: 2, stopIfTrue: true, format: {bold: true}});
});
it("rejects a late collision without publishing the earlier copied collection or consuming IDs", () => {
  const catalog = ["v", "cf", "rule-11"], before = JSON.stringify(sheet);
  expect(() => copyRangeRules(sheet, sheet, bounds, start, 10, catalog, budget())).toThrow(/collides/);
  expect(JSON.stringify(sheet)).toBe(before);
  expect(catalog).toEqual(["v", "cf", "rule-11"]);
  expect(copyRangeRules(sheet, sheet, bounds, start, 10, ["v", "cf"], budget()).nextRule).toBe(12);
  expect(() => copyRangeRules(sheet, sheet, bounds, start, Number.MAX_SAFE_INTEGER, ["v", "cf"], budget())).toThrow(/exhausted/);
});
it("blank source coverage clears destination rules without allocating identities", () => {
  const copied = copyRangeRules(sheet, sheet, {topLeft: {row: 10, col: 0}, bottomRight: {row: 12, col: 0}}, range.start,
    Number.MAX_SAFE_INTEGER, ["v", "cf"], budget());
  expect(copied).toEqual({dataValidationRules: [], conditionalFormats: [], nextRule: Number.MAX_SAFE_INTEGER});
});
