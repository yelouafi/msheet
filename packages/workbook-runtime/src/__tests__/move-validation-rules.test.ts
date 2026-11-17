import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {moveValidationRules} from "../features/move-validation-rules";
import {moveRangeRulePlacements} from "../features/move-range-rule-placements";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import {ownData} from "../internal/owned-data";
import type {AuthoredDataValidationRule} from "../model/workbook";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const source = {id: "s", name: "Source", rows: 100, cols: 100}, target = {...source, id: "t", name: "Target"};
const range = (first: number, last: number, col = 0) => ({start: {row: first, col}, end: {row: last, col}});
const rule = (condition: AuthoredDataValidationRule["condition"] = {kind: "number", mode: "decimal", operator: "between",
  operand: {kind: "formula", formula: "=A1+Z9"}, operand2: {kind: "formula", formula: "=$A$1+100"}}) => ownData<AuthoredDataValidationRule>({
  id: "r", ranges: [range(0, 4)], condition, invalidBehavior: "reject", allowBlank: true,
  inputMessage: {title: "Input", message: "Choose a value"}, errorMessage: {title: "Invalid", message: "Try again"}});
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}};
const scope = (cross = false) => createMoveFormulaNameScope([], [source, target], "s", cross ? "t" : "s", null, budget());

it("projects numeric formula anchors and preserves messages across overlapping retained and moved pieces", () => {
  const original = rule(), rules = [original], start = {row: 1, col: 0};
  const plan = moveRangeRulePlacements(rules, rules, source, source, bounds, start, 1, ["r"], budget());
  const result = moveValidationRules(plan.placements, [source], {bounds, start, nameScope: scope()}, budget(), registry)[0].rules;
  expect(result).toHaveLength(1);
  expect(result[0]).toMatchObject({ranges: [range(1, 4)], condition: {formulaAnchor: {row: 1, col: 0},
    operand: {kind: "formula", formula: "=A2+Z9"}, operand2: {kind: "formula", formula: "=$A$2+100"}},
    invalidBehavior: "reject", allowBlank: true, inputMessage: original.inputMessage, errorMessage: original.errorMessage});
  const read = (slot: number, row: number) => readStructuralFormulaBinding(result[0].formulaBindings![slot].bindings
    .find(binding => row >= binding.range.start.row && row <= binding.range.end.row)!, {row, col: 0}, budget(), registry);
  expect(read(0, 1)).toBe("=A2+Z9"); expect(read(0, 3)).toBe("=A4+Z12"); expect(read(1, 4)).toBe("=$A$2+100");
  expect(original.formulaBindings).toBeUndefined();
});

it("moves list source references for moved and retained third-sheet rules", () => {
  const original = rule({kind: "list", source: {kind: "reference", formula: "=Source!$A$2:$A$1"}, formulaAnchor: {row: 0, col: 0}});
  const start = {row: 8, col: 2}, refs = {...source, id: "refs", name: "Refs"};
  const plan = moveRangeRulePlacements([original], [], source, target, bounds, start, 1, ["r"], budget());
  const result = moveValidationRules([...plan.placements, {rule: {...original, ranges: [range(10, 10)]}, id: "dependent", sheetId: "refs",
    ranges: [range(10, 10)], kind: "retained"}], [source, target, refs], {bounds, start, nameScope: scope(true)}, budget(), registry);
  expect(result.map(sheet => sheet.rules.map(next => next.condition))).toEqual([
    [{kind: "list", source: {kind: "reference", formula: "=Target!$C$10:$C$9"}, formulaAnchor: {row: 2, col: 0}}],
    [{kind: "list", source: {kind: "reference", formula: "=$C$10:$C$9"}, formulaAnchor: {row: 8, col: 2}}],
    [{kind: "list", source: {kind: "reference", formula: "=Target!$C$10:$C$9"}, formulaAnchor: {row: 10, col: 0}}],
  ]);
  expect(original.condition).toEqual({kind: "list", source: {kind: "reference", formula: "=Source!$A$2:$A$1"}, formulaAnchor: {row: 0, col: 0}});
});

it("preserves broken list tombstones and checkbox presentation", () => {
  const broken = rule({kind: "list", source: {kind: "reference", formula: "=#REF!"}, formulaAnchor: {row: 0, col: 0}});
  const checkbox = ownData({...rule({kind: "boolean"}), id: "check", presentation: {kind: "checkbox" as const}});
  const start = {row: 8, col: 2};
  const result = moveValidationRules([broken, checkbox].map(rule => ({rule, id: rule.id, sheetId: "t",
    ranges: [range(8, 9, 2)], kind: "moved" as const})), [source, target], {bounds, start, nameScope: scope(true)}, budget(), registry);
  expect(result[0].rules).toEqual([]);
  expect(result[1].rules[0].condition).toEqual({...broken.condition, formulaAnchor: {row: 8, col: 2}});
  expect(result[1].rules[1]).toMatchObject({condition: {kind: "boolean"}, presentation: {kind: "checkbox"}});
});

it("rejects partial list sources and invalid slots while preserving named-source scope", () => {
  const start = {row: 8, col: 2}, move = {bounds, start, nameScope: scope(true)};
  const compose = (original: ReturnType<typeof rule>, nameScope = move.nameScope) => moveValidationRules([{rule: original,
    id: "r", sheetId: "t", ranges: [range(8, 9, 2)], kind: "moved"}], [source, target], {...move, nameScope}, budget(), registry);
  expect(() => compose(rule({kind: "list", source: {kind: "reference", formula: "=Source!$A$2:$A$3"}, formulaAnchor: {row: 0, col: 0}}))).toThrow(/partially/);
  expect(() => compose(ownData({...rule(), formulaBindings: []}))).toThrow(/match/);
  const named = rule({kind: "list", source: {kind: "namedRange", name: "Choices"}});
  const local = createMoveFormulaNameScope([{name: "Choices", scope: {kind: "worksheet", sheetId: "s"}}], [source, target], "s", "t", null, budget());
  const movedNamed = compose(named, local)[1].rules[0];
  expect(readStructuralFormulaBinding(movedNamed.formulaBindings![0].bindings[0], {row: 8, col: 2}, budget(), registry)).toBe("=Source!Choices");
  expect(compose(named)[1].rules[0].condition).toEqual(named.condition);
});

it("preflights every custom formula instance and rejects exhausted work", () => {
  const original = rule({kind: "customFormula", formula: "=SUM(A1:A2)", formulaAnchor: {row: 0, col: 0}});
  const placement = {rule: original, id: "r", sheetId: "s", ranges: original.ranges, kind: "retained" as const};
  const move = {bounds: {topLeft: {row: 3, col: 0}, bottomRight: {row: 4, col: 0}}, start: {row: 8, col: 2}, nameScope: scope()};
  expect(() => moveValidationRules([placement], [source], move, budget(), registry)).toThrow(/partial/i);
  expect(() => moveValidationRules([placement], [source], move,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})), registry)).toThrow(/maxMaterializedCells/);
  expect(original.formulaBindings).toBeUndefined();
});
