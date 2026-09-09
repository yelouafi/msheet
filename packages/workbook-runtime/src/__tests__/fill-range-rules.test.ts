import {expect, it} from "vitest";
import {fillRangeRules} from "../features/fill-range-rules";
import {prepareFillRangeGeometry} from "../features/fill-range-geometry";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const range = {start: {row: 0, col: 0}, end: {row: 5, col: 0}};
const sheet = ownData({id: "s", name: "Sheet", rows: 1000000, cols: 20,
  dataValidationRules: [{id: "v", ranges: [range], allowBlank: true, invalidBehavior: "reject" as const,
    condition: {kind: "customFormula" as const, formula: "=A1>0", formulaAnchor: {row: 0, col: 0}}}],
  conditionalFormats: [{id: "cf", ranges: [range], priority: 2, stopIfTrue: true,
    condition: {type: "formula" as const, formula: "=A1>0"}, format: {bold: true}}],
});
const geometry = prepareFillRangeGeometry(range, "down", sheet, budget());
it("retains skipped and source coverage and creates one copied owner per original rule", () => {
  const targets = [{topLeft: {row: 1, col: 0}, bottomRight: {row: 2, col: 0}}, {topLeft: {row: 4, col: 0}, bottomRight: {row: 4, col: 0}}];
  const result = fillRangeRules(sheet, geometry, targets, 10, ["v", "cf"], budget());
  expect(result.nextRule).toBe(12);
  for (const rules of [result.dataValidationRules, result.conditionalFormats]) {
    expect(rules).toHaveLength(2);
    expect(rules[0].ranges).toEqual([0, 3, 5].map(row => ({start: {row, col: 0}, end: {row, col: 0}})));
    expect(rules[1].ranges).toEqual(targets.map(target => ({start: target.topLeft, end: target.bottomRight})));
    const bindings = rules[1].formulaBindings![0].bindings;
    expect(readStructuralFormulaBinding(bindings[1], {row: 4, col: 0}, budget())).toBe("=A5>0");
  }
  expect(result.conditionalFormats[1]).toMatchObject({id: "rule-11", priority: 2, stopIfTrue: true, format: {bold: true}});
  expect(sheet.dataValidationRules[0].ranges).toEqual([range]);
});
it("clears rules for blank source coverage without allocating IDs", () => {
  const plan = prepareFillRangeGeometry({start: {row: 0, col: 0}, end: {row: 6, col: 0}}, "up", sheet, budget());
  const result = fillRangeRules(sheet, plan, [plan.target!], Number.MAX_SAFE_INTEGER, ["v", "cf"], budget());
  expect(result).toEqual({dataValidationRules: [], conditionalFormats: [], nextRule: Number.MAX_SAFE_INTEGER});
});
it("keeps million-row populations and formula programs compact", () => {
  const plan = prepareFillRangeGeometry({start: range.start, end: {row: 999999, col: 0}}, "down", sheet, budget());
  const result = fillRangeRules(sheet, plan, [plan.target!], 10, ["v", "cf"], budget());
  expect(result.conditionalFormats).toHaveLength(2);
  expect(result.conditionalFormats[1].ranges).toEqual([{start: {row: 1, col: 0}, end: {row: 999999, col: 0}}]);
  expect(result.conditionalFormats[1].formulaBindings![0].bindings).toHaveLength(1);
  expect(result.nextRule).toBe(12);
});
it("isolates late identity collisions and budget failures", () => {
  const before = JSON.stringify(sheet);
  expect(() => fillRangeRules(sheet, geometry, [geometry.target!], 10, ["v", "cf", "rule-11"], budget())).toThrow("collides");
  expect(() => fillRangeRules(sheet, geometry, [geometry.target!], 10, ["v", "cf"],
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 2})))).toThrow("maxMaterializedCells");
  expect(JSON.stringify(sheet)).toBe(before);
  expect(fillRangeRules(sheet, geometry, [], 10, ["v", "cf"], budget())).toMatchObject({nextRule: 10, dataValidationRules: sheet.dataValidationRules, conditionalFormats: sheet.conditionalFormats});
});

it("keeps color-scale coverage in one population across a broken threshold boundary", () => {
  const source = ownData({...sheet, dataValidationRules: [], conditionalFormats: [{id: "cf", priority: 0, format: {},
    ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}],
    condition: {type: "colorScale" as const, minColor: "#ff0000", maxColor: "#0000ff",
      min: {type: "formula" as const, value: {kind: "formula" as const, formula: "=A4"}}, max: {type: "max" as const}}}]});
  const plan = prepareFillRangeGeometry(range, "up", source, budget());
  const result = fillRangeRules(source, plan, [plan.target!], 10, ["cf"], budget());
  expect(result.conditionalFormats).toHaveLength(2);
  const copied = result.conditionalFormats[1];
  expect(copied.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 4, col: 0}}]);
  expect(result.nextRule).toBe(11);
  const binding = copied.formulaBindings![0].bindings[0];
  expect(readStructuralFormulaBinding(binding, {row: 0, col: 0}, budget())).toBe("=#REF!");
  expect(readStructuralFormulaBinding(binding, {row: 2, col: 0}, budget())).toBe("=A1");
});
