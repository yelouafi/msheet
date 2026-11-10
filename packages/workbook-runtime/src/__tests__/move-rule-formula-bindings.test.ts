import {expect, it} from "vitest";
import {createFormulaFunctionRegistry} from "@msheet/formula-language";
import {moveRuleFormulaBindings as constructMoveRuleFormulaBindings} from "../features/move-rule-formula-bindings";
import {createRuleFormulaSlots} from "../features/create-rule-formula-slots";
import {copyRuleFormulaBindings} from "../features/copy-rule-formula-bindings";
import {createMoveFormulaNameScope} from "../features/move-formula-name-scope";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {decodeDocumentFormulaBindings} from "../features/document-formula-binding";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const registry = createFormulaFunctionRegistry([], {includeDefaultPacks: false});
const moveRuleFormulaBindings = (...args: [Parameters<typeof constructMoveRuleFormulaBindings>[0],
  Parameters<typeof constructMoveRuleFormulaBindings>[1], Parameters<typeof constructMoveRuleFormulaBindings>[2],
  Parameters<typeof constructMoveRuleFormulaBindings>[3]]) => constructMoveRuleFormulaBindings(...args, registry);
const source = {id: "a", name: "Source", rows: 1_000_000, cols: 100}, target = {...source, id: "b", name: "Target"};
const range = (start: number, end: number, col = 0) => ({start: {row: start, col}, end: {row: end, col}});
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 0}};
const formula = "=A1+$A$1+Z9";
const slots = () => createRuleFormulaSlots([formula], [range(0, 4)], {row: 0, col: 0}, source, budget())!;
const scope = (cross = false) => createMoveFormulaNameScope([], [source, target], source.id, cross ? target.id : source.id, null, budget());

it("rejects a partial reference in an interior instance before returning a move plan", () => {
  const coverage = [range(0, 9)];
  const original = createRuleFormulaSlots(["=SUM(A1:A2)"], coverage, {row: 0, col: 0}, source, budget())!;
  expect(() => moveRuleFormulaBindings(original, {kind: "retained", ranges: coverage, host: source},
    {bounds: {topLeft: {row: 4, col: 0}, bottomRight: {row: 5, col: 0}}, start: {row: 0, col: 1}, nameScope: scope()},
    budget())).toThrow(/partial/i);
  expect(original[0].bindings[0].transforms).toEqual([]);
});

it("constructs separate retained and moved programs without flattening their original basis", () => {
  const original = slots(), move = {bounds, start: {row: 1, col: 0}, nameScope: scope()};
  const retained = moveRuleFormulaBindings(original, {kind: "retained", ranges: [range(3, 4)], host: source}, move, budget());
  const moved = moveRuleFormulaBindings(original, {kind: "moved", ranges: [range(1, 2)], host: source}, move, budget());
  const read = (binding: (typeof moved)[0]["bindings"][number], row: number) => readStructuralFormulaBinding(binding, {row, col: 0}, budget(), registry);
  expect(read(moved[0].bindings[0], 1)).toBe("=A2+$A$2+Z9");
  expect(read(moved[0].bindings[0], 2)).toBe("=A3+$A$2+Z10");
  expect(read(retained[0].bindings[0], 3)).toBe("=A4+$A$2+Z12");
  expect(read(retained[0].bindings[0], 4)).toBe("=A5+$A$2+Z13");
  for (const result of [retained, moved]) {
    expect(result[0].formula).toBe(formula);
    expect(result[0].bindings[0].basis).toEqual(original[0].bindings[0].basis);
    expect(Object.isFrozen(result[0].bindings[0].transforms)).toBe(true);
  }
  expect(original[0].bindings[0].transforms).toEqual([]);
});

it("composes prior copy programs with cross-sheet movement and round-trips exact coverage", () => {
  const original = createRuleFormulaSlots(["=Rate+A1+Z9"], [range(0, 1)], {row: 0, col: 0}, source, budget())!;
  const copied = copyRuleFormulaBindings(original, source, source, bounds, {row: 3, col: 0}, budget());
  const move = {bounds: {topLeft: {row: 3, col: 0}, bottomRight: {row: 4, col: 0}}, start: {row: 5, col: 2},
    nameScope: createMoveFormulaNameScope([{name: "Rate", scope: {kind: "worksheet", sheetId: source.id}}], [source, target], "a", "b", null, budget())};
  const coverage = [range(5, 6, 2)];
  const moved = moveRuleFormulaBindings(copied, {kind: "moved", ranges: coverage, host: target}, move, budget());
  expect(moved[0].bindings[0].basis.host).toEqual({id: "b", name: "Target"});
  expect(moved[0].bindings[0].basis.anchor).toEqual({row: 0, col: 0});
  expect(readStructuralFormulaBinding(moved[0].bindings[0], {row: 5, col: 2}, budget(), registry)).toBe("=Source!Rate+C6+Source!Z12");
  expect(readStructuralFormulaBinding(moved[0].bindings[0], {row: 6, col: 2}, budget(), registry)).toBe("=Source!Rate+C7+Source!Z13");
  expect(decodeDocumentFormulaBindings(JSON.parse(JSON.stringify(moved[0].bindings)), "b", coverage, target, budget())).toEqual(moved[0].bindings);
  expect(copied[0].bindings[0].basis.host.id).toBe("a");
});

it("constructs retained third-sheet reference programs without rehosting their names", () => {
  const host = {...source, id: "c", name: "Refs"}, coverage = [range(8, 8)];
  const original = createRuleFormulaSlots(["=Source!A1+Rate"], coverage, {row: 8, col: 0}, host, budget())!;
  const moved = moveRuleFormulaBindings(original, {kind: "retained", ranges: coverage, host},
    {bounds, start: {row: 5, col: 2}, nameScope: scope(true)}, budget());
  expect(readStructuralFormulaBinding(moved[0].bindings[0], {row: 8, col: 0}, budget(), registry)).toBe("=Target!C6+Rate");
  expect(moved[0].bindings[0].basis.host.id).toBe("c");
});

it("rejects missing or overlapping program coverage and mismatched hosts before returning a plan", () => {
  const original = createRuleFormulaSlots([formula], [range(0, 0)], {row: 0, col: 0}, source, budget())!;
  const move = {bounds, start: {row: 5, col: 2}, nameScope: scope(true)};
  const placement = {kind: "moved" as const, ranges: [range(5, 6, 2)], host: target};
  expect(() => moveRuleFormulaBindings(original, placement, move, budget())).toThrow(/coverage/);
  const duplicated = [{...original[0], bindings: [...original[0].bindings, ...original[0].bindings]}];
  expect(() => moveRuleFormulaBindings(duplicated, {...placement, ranges: [range(5, 5, 2)]}, move, budget())).toThrow(/Overlapping/);
  expect(() => moveRuleFormulaBindings(slots(), {...placement, host: source}, move, budget())).toThrow(/destination host/);
  expect(() => moveRuleFormulaBindings(slots(), {...placement, ranges: [range(1048576, 1048576, 2)]}, move, budget())).toThrow(/coordinate/);
  expect(() => moveRuleFormulaBindings(slots(), {...placement, ranges: [range(7, 7, 2)]}, move, budget())).toThrow(/source range/);
  const foreign = [{...original[0], bindings: original[0].bindings.map(binding => ({...binding, basis: {...binding.basis, host: {id: "c", name: "Other"}}}))}];
  expect(() => moveRuleFormulaBindings(foreign, {...placement, ranges: [range(5, 5, 2)]}, move, budget())).toThrow(/different host/);
});

it("constructs million-row sparse programs using rectangle work and rejects exhausted budgets", () => {
  const original = createRuleFormulaSlots(["=$A$1"], [range(0, 999_999)], {row: 0, col: 0}, source, budget())!;
  const move = {bounds: {topLeft: {row: 0, col: 0}, bottomRight: {row: 999_999, col: 0}}, start: {row: 0, col: 1}, nameScope: scope()};
  const placement = {kind: "moved" as const, ranges: [range(0, 999_999, 1)], host: source};
  const moved = moveRuleFormulaBindings(original, placement, move,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 30, maxMaterializedCells: 100, maxDependencyEdges: 100})));
  expect(moved[0].bindings).toHaveLength(1);
  expect(readStructuralFormulaBinding(moved[0].bindings[0], {row: 999_999, col: 1}, budget(), registry)).toBe("=$B$1");
  expect(() => moveRuleFormulaBindings(original, placement, move,
    createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow(/maxMaterializedCells/);
  expect(original[0].bindings[0].transforms).toEqual([]);
});
