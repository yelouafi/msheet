import {expect, it} from "vitest";
import {createFormulaFunctionRegistry, translateFormulaReferences} from "@msheet/formula-language";
import {moveConditionalFormatRules} from "../features/move-conditional-format-rules";
import {moveRangeRulePlacements} from "../features/move-range-rule-placements";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
import type {AuthoredConditionalFormatRule} from "../model/workbook";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const source = {id: "s", name: "Source", rows: 100, cols: 20}, target = {...source, id: "t", name: "Target"};
const range = (first: number, last: number, col = 0) => ({start: {row: first, col}, end: {row: last, col}});
const rule = (formula = "=A1+$A$1+Z9") => ownData<AuthoredConditionalFormatRule>({id: "r", ranges: [range(0, 4)],
  priority: 7, stopIfTrue: true, condition: {type: "formula", formula}, format: {bgColor: "#ff0000", bold: true}});
const scope = (cross = false) => createMoveFormulaNameScope([], [source, target], "s", cross ? "t" : "s", null, budget());
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}};

it("joins retained and moved pieces into one conditional-format population with exact formulas", () => {
  const original = rule(), rules = [original], start = {row: 1, col: 0};
  const plan = moveRangeRulePlacements(rules, rules, source, source, bounds, start, 1, ["r"], budget());
  const result = moveConditionalFormatRules(plan.placements, [source], {bounds, start, nameScope: scope()}, budget(), registry);
  expect(result).toHaveLength(1); expect(result[0].rules).toHaveLength(1);
  const moved = result[0].rules[0];
  expect(moved).toMatchObject({id: "r", priority: 7, stopIfTrue: true, format: original.format, ranges: [range(1, 4)]});
  const read = (row: number) => {
    const binding = moved.formulaBindings![0].bindings.find(item => row >= item.range.start.row && row <= item.range.end.row)!;
    return readStructuralFormulaBinding(binding, {row, col: 0}, budget(), registry);
  };
  expect(read(1)).toBe("=A2+$A$2+Z9"); expect(read(2)).toBe("=A3+$A$2+Z10");
  expect(read(3)).toBe("=A4+$A$2+Z12"); expect(read(4)).toBe("=A5+$A$2+Z13");
  expect(original.formulaBindings).toBeUndefined();
});

it("keeps split identities and threshold metadata while moving cross-sheet references", () => {
  const original = ownData({...rule(), condition: {type: "colorScale" as const, minColor: "#ff0000", maxColor: "#0000ff",
    min: {type: "formula" as const, value: {kind: "formula" as const, formula: "=A1+Z9"}}, max: {type: "max" as const}}});
  const start = {row: 8, col: 2};
  const plan = moveRangeRulePlacements([original], [], source, target, bounds, start, 1, ["r"], budget());
  const result = moveConditionalFormatRules(plan.placements, [source, target], {bounds, start, nameScope: scope(true)}, budget(), registry);
  expect(result).toHaveLength(2);
  expect(result.map(item => item.rules.length)).toEqual([1, 1]);
  const kept = result.find(item => item.sheetId === "s")!.rules[0], moved = result.find(item => item.sheetId === "t")!.rules[0];
  expect(kept.id).toBe("r"); expect(moved.id).toBe("rule-1");
  expect(moved.formulaAnchor).toEqual({row: 8, col: 2});
  expect(moved.condition).toEqual({...original.condition,
    min: {type: "formula", value: {kind: "formula", formula: "=C9+Source!Z9"}}});
  expect(moved.formulaBindings).toBeUndefined();
  expect(moved.ranges).toEqual([{start: {row: 8, col: 2}, end: {row: 9, col: 2}}]);
  expect(moved.condition.type).toBe("colorScale");
  if (moved.condition.type !== "colorScale" || moved.condition.min?.type !== "formula") throw Error("Expected formula threshold");
  expect(translateFormulaReferences(moved.condition.min.value.formula, 1, 0)).toBe("=C10+Source!Z10");
  expect(kept.ranges).toEqual([range(2, 4)]);
  expect(kept.formulaBindings).toBeUndefined();
});

it("preserves one nonformula statistical rule across disjoint placements", () => {
  const original = ownData({...rule(), condition: {type: "duplicateValues" as const, operator: "duplicate" as const}}), rules = [original], start = {row: 8, col: 0};
  const plan = moveRangeRulePlacements(rules, rules, source, source, bounds, start, 1, ["r"], budget());
  const result = moveConditionalFormatRules(plan.placements, [source], {bounds, start, nameScope: scope()}, budget(), registry);
  expect(result[0].rules).toHaveLength(1);
  expect(result[0].rules[0].ranges).toEqual([range(2, 4), range(8, 9)]);
  expect(result[0].rules[0].formulaBindings).toBeUndefined();
});

it("rejects invalid owners, unmatched formulas, Pivot scope and interior replay failures atomically", () => {
  const original = rule("=SUM(A1:A2)"), start = {row: 8, col: 2};
  const placement = {rule: original, id: "r", sheetId: "s", ranges: original.ranges, kind: "retained" as const};
  const move = {bounds: {topLeft: {row: 3, col: 0}, bottomRight: {row: 4, col: 0}}, start, nameScope: scope()};
  const compose = (placements: Parameters<typeof moveConditionalFormatRules>[0]) => moveConditionalFormatRules(placements, [source], move, budget(), registry);
  expect(() => compose([placement])).toThrow(/partial/i);
  expect(() => compose([{...placement, rule: ownData({...original, formulaBindings: []})}])).toThrow(/match/);
  expect(() => compose([{...placement, rule: ownData({...original, scope: {kind: "pivotTableValues", pivotTableId: "p", measureId: "m"}})}])).toThrow(/Pivot/);
  expect(() => compose([{...placement, sheetId: "missing"}])).toThrow(/placement/);
  expect(original.formulaBindings).toBeUndefined();
});

it("returns explicit empty collections and validates nonformula coverage and resource limits", () => {
  const move = {bounds, start: {row: 8, col: 2}, nameScope: scope(true)};
  expect(moveConditionalFormatRules([], [source, target], move, budget(), registry)).toEqual([
    {sheetId: "s", rules: []}, {sheetId: "t", rules: []}]);
  const original = ownData({...rule(), condition: {type: "duplicateValues" as const, operator: "duplicate" as const}});
  const placement = {rule: original, id: "r", sheetId: "s", ranges: [range(1048576, 1048576)], kind: "retained" as const};
  expect(() => moveConditionalFormatRules([placement], [source, target], move, budget(), registry)).toThrow(/coverage/);
  expect(() => moveConditionalFormatRules([{...placement, ranges: original.ranges}], [source, target], move,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})), registry)).toThrow(/maxMaterializedCells/);
});
