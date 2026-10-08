import {expect, it} from "vitest";
import {copyConditionalFormatRule, retainConditionalFormatRuleOutside} from "../features/copy-conditional-format-rule";
import {createRuleFormulaBindingReader} from "../features/rule-formula-binding-reader";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
import type {AuthoredConditionalFormatRule} from "../model/workbook";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {id: "s", name: "Source", rows: 20, cols: 20}, target = {...source, id: "t", name: "Target"};
const range = {start: {row: 2, col: 2}, end: {row: 5, col: 3}}, bounds = {topLeft: {row: 3, col: 2}, bottomRight: {row: 4, col: 3}};
const rule = (): AuthoredConditionalFormatRule => ({id: "old", ranges: [range, range], priority: 7, stopIfTrue: true,
  condition: {type: "formula", formula: "=A1>$B$1"}, format: {bgColor: "#ff0000", bold: true}});
it("copies one formula population with original priority/style and translated cross-sheet programs", () => {
  const original = ownData(rule()), copied = copyConditionalFormatRule(original, "new", source, target, bounds, {row: 10, col: 8}, budget())!;
  expect(copied).toMatchObject({priority: 7, stopIfTrue: true, format: original.format, formulaAnchor: {row: 10, col: 8}});
  expect(copied.ranges).toEqual([{start: {row: 10, col: 8}, end: {row: 11, col: 9}}]);
  const slot = copied.formulaBindings![0], reader = createRuleFormulaBindingReader([{sheetId: target.id, ruleId: copied.id, ...slot}], budget());
  expect(reader.resolve({sheetId: target.id, ruleId: copied.id, formula: slot.formula, cell: {row: 11, col: 9}})).toBe("=H10>$B$1");
  expect(original.formulaBindings).toBeUndefined();
});
it("captures formulas in color-scale thresholds without changing threshold/style metadata", () => {
  const original = ownData({...rule(), condition: {type: "colorScale" as const, minColor: "#ff0000", maxColor: "#0000ff",
    min: {type: "formula" as const, value: {kind: "formula" as const, formula: "=A1"}}, max: {type: "max" as const}}});
  const copied = copyConditionalFormatRule(original, "new", source, target, bounds, {row: 10, col: 8}, budget())!;
  expect(copied.condition).toEqual(original.condition);
  expect(copied.formulaBindings?.map(slot => slot.formula)).toEqual(["=A1"]);
});
it("retains original anchors outside the paste and keeps Pivot-scoped ownership intact", () => {
  const original = ownData(rule()), cut = {topLeft: range.start, bottomRight: {row: 3, col: 3}};
  expect(retainConditionalFormatRuleOutside(original, source, cut, budget())).toMatchObject({formulaAnchor: {row: 2, col: 2}, ranges: [{start: {row: 4, col: 2}, end: range.end}]});
  const scoped = ownData({...rule(), scope: {kind: "pivotTableValues" as const, pivotTableId: "p", measureId: "m"}});
  expect(copyConditionalFormatRule(scoped, "new", source, target, bounds, {row: 10, col: 8}, budget())).toBeNull();
  expect(retainConditionalFormatRuleOutside(scoped, source, cut, budget())).toBe(scoped);
});
