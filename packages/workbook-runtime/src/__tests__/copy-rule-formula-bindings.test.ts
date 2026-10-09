import {expect, it} from "vitest";
import {copyRuleFormulaBindings} from "../features/copy-rule-formula-bindings";
import {prepareStructuralFormulaBindings, readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createRuleFormulaBindingReader} from "../features/rule-formula-binding-reader";
import {copyCellContent} from "../features/copy-cell-content";
import {AxisSplice} from "../internal/axis-splice";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "s", name: "Data"}, grid = {rows: 30, cols: 20};
it("copies clipped historical programs and translates each resolved instance exactly once", () => {
  const formula = "=SUM(A6:$C$9)", basis = {formula, anchor: {row: 0, col: 0}, host, target: host};
  const bindings = prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 14, col: 3}}],
    "row", new AxisSplice("delete", 30, 5, 2), budget());
  const bounds = {topLeft: {row: 2, col: 1}, bottomRight: {row: 10, col: 2}}, start = {row: 15, col: 6};
  const copied = copyRuleFormulaBindings([{formula, bindings}], grid, grid, bounds, start, budget());
  const reader = createRuleFormulaBindingReader([{sheetId: host.id, ruleId: "copy", formula, bindings: copied[0].bindings}], budget());
  for (let row = 2; row <= 10; row++) for (let col = 1; col <= 2; col++) {
    const original = bindings.find(binding => row >= binding.range.start.row && row <= binding.range.end.row && col >= binding.range.start.col && col <= binding.range.end.col)!;
    const cell = {row: row + 13, col: col + 5};
    const expected = copyCellContent({kind: "formula", formula: readStructuralFormulaBinding(original, {row, col}, budget())}, {row, col}, cell, host.name, budget());
    expect(reader.resolve({sheetId: host.id, ruleId: "copy", formula, cell})).toBe(expected.kind === "formula" ? expected.formula : "");
  }
  expect(copied[0].formula).toBe(formula);
  expect(copied[0].bindings).toHaveLength(4);
  expect(copied[0].bindings.every(binding => binding.basis.anchor.row === 0)).toBe(true);
  expect(bindings).toHaveLength(5);
  expect(bindings.every(binding => binding.transforms.length === 1)).toBe(true);
});
it("keeps empty slots explicit and does not enumerate huge binding coverage", () => {
  const formula = "=A1", large = {rows: 1000000, cols: 1000000};
  const binding = {range: {start: {row: 0, col: 0}, end: {row: 999998, col: 999998}},
    basis: {formula, anchor: {row: 0, col: 0}, host, target: host}, transforms: []};
  const result = copyRuleFormulaBindings([{formula, bindings: [binding]}, {formula: "=B1", bindings: []}], large, large,
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 999998, col: 999998}}, {row: 1, col: 1},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 3, maxMaterializedCells: 12})));
  expect(result[0].bindings).toHaveLength(1);
  expect(result[0].bindings[0].transforms).toHaveLength(2);
  expect(result[1]).toEqual({formula: "=B1", bindings: []});
  expect(Object.isFrozen(result[0].bindings[0].transforms)).toBe(true);
});
