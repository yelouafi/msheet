import {expect, it} from "vitest";
import {fillRuleFormulaBindings} from "../features/fill-rule-formula-bindings";
import {fillRuleCoverage} from "../features/fill-rule-coverage";
import {prepareFillRangeGeometry} from "../features/fill-range-geometry";
import {prepareStructuralFormulaBindings, readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {copyCellContent} from "../features/copy-cell-content";
import {AxisSplice} from "../internal/axis-splice";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "s", name: "Data"}, grid = {rows: 1000000, cols: 1000000};
it.each(["down", "up", "left", "right"] as const)("copies resolved historical donor formulas for %s", direction => {
  const formula = "=SUM(A6:$C$9)", basis = {formula, anchor: {row: 0, col: 0}, host, target: host};
  const bindings = prepareStructuralFormulaBindings(basis, [{start: {row: 0, col: 0}, end: {row: 14, col: 10}}],
    "row", new AxisSplice("delete", 30, 5, 2), budget());
  const geometry = prepareFillRangeGeometry({start: {row: 2, col: 2}, end: {row: 8, col: 8}}, direction, grid, budget());
  const copied = fillRuleFormulaBindings([{formula, bindings}], geometry, [geometry.target!], budget());
  for (let row = geometry.target!.topLeft.row; row <= geometry.target!.bottomRight.row; row++)
    for (let col = geometry.target!.topLeft.col; col <= geometry.target!.bottomRight.col; col++) {
      const destination = {row, col}, source = {...destination, [geometry.axis]: geometry.sourceIndex};
      const original = bindings.find(binding => source.row >= binding.range.start.row && source.row <= binding.range.end.row
        && source.col >= binding.range.start.col && source.col <= binding.range.end.col)!;
      const output = copied[0].bindings.find(binding => row >= binding.range.start.row && row <= binding.range.end.row
        && col >= binding.range.start.col && col <= binding.range.end.col)!;
      const expected = copyCellContent({kind: "formula", formula: readStructuralFormulaBinding(original, source, budget())}, source, destination, host.name, budget());
      expect(readStructuralFormulaBinding(output, destination, budget())).toBe(expected.kind === "formula" ? expected.formula : "");
    }
  expect(bindings).toHaveLength(5);
  expect(bindings.every(binding => binding.transforms.length === 1)).toBe(true);
});
it("clips coverage to source lanes and successful target ranges", () => {
  const geometry = prepareFillRangeGeometry({start: {row: 0, col: 0}, end: {row: 9, col: 9}}, "down", grid, budget());
  expect(fillRuleCoverage([{start: {row: 0, col: 2}, end: {row: 1, col: 4}},
    {start: {row: 5, col: 0}, end: {row: 6, col: 9}}], geometry,
    [{topLeft: {row: 1, col: 3}, bottomRight: {row: 5, col: 3}}], budget()))
    .toEqual([{start: {row: 1, col: 3}, end: {row: 5, col: 3}}]);
});
it("keeps million-row copies compact and retains empty formula slots", () => {
  const formula = "=A1", geometry = prepareFillRangeGeometry({start: {row: 0, col: 0}, end: {row: 999999, col: 0}}, "down", grid, budget());
  const binding = {range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, basis: {formula, anchor: {row: 0, col: 0}, host, target: host}, transforms: []};
  const result = fillRuleFormulaBindings([{formula, bindings: [binding]}, {formula: "=B1", bindings: []}], geometry, [geometry.target!],
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 5, maxMaterializedCells: 12, maxExpressionSteps: 20})));
  expect(result[0].bindings).toHaveLength(1);
  expect(result[0].bindings[0].range).toEqual({start: {row: 1, col: 0}, end: {row: 999999, col: 0}});
  expect(readStructuralFormulaBinding(result[0].bindings[0], {row: 999999, col: 0}, budget())).toBe("=A1000000");
  expect(result[1]).toEqual({formula: "=B1", bindings: []});
});
it("repeats historical donor formulas across partial blocks in all directions", async () => {
  const {prepareAutofillRangeGeometry} = await import("../features/autofill-range-geometry");
  const formula = "=E5+$A$1", source = {start: {row: 8, col: 8}, end: {row: 9, col: 9}};
  const bindings = prepareStructuralFormulaBindings({formula, anchor: {row: 2, col: 2}, host, target: host},
    [{start: {row: 2, col: 2}, end: {row: 14, col: 14}}], "row", new AxisSplice("delete", 30, 5, 2), budget());
  for (const target of [{row: 3, col: 8}, {row: 14, col: 8}, {row: 8, col: 3}, {row: 8, col: 14}]) {
    const geometry = prepareAutofillRangeGeometry(source, target, grid, budget());
    const output = fillRuleFormulaBindings([{formula, bindings}], geometry, [geometry.target!], budget())[0].bindings;
    for (let row = geometry.target!.topLeft.row; row <= geometry.target!.bottomRight.row; row++) {
      for (let col = geometry.target!.topLeft.col; col <= geometry.target!.bottomRight.col; col++) {
        const destination = {row, col}, donor = {...destination, [geometry.axis]: 8 + ((destination[geometry.axis] - 8) % 2 + 2) % 2};
        const original = bindings.find(binding => donor.row >= binding.range.start.row && donor.row <= binding.range.end.row && donor.col >= binding.range.start.col && donor.col <= binding.range.end.col)!;
        const copied = output.find(binding => row >= binding.range.start.row && row <= binding.range.end.row && col >= binding.range.start.col && col <= binding.range.end.col)!;
        const expected = copyCellContent({kind: "formula", formula: readStructuralFormulaBinding(original, donor, budget())}, donor, destination, host.name, budget());
        expect(readStructuralFormulaBinding(copied, destination, budget())).toBe(expected.kind === "formula" ? expected.formula : "");
      }
    }
  }
});
it("keeps a repeated single-row formula population compact", async () => {
  const {prepareAutofillRangeGeometry} = await import("../features/autofill-range-geometry");
  const source = {start: {row: 0, col: 0}, end: {row: 0, col: 0}}, formula = "=A1>0";
  const geometry = prepareAutofillRangeGeometry(source, {row: 99999, col: 0}, {rows: 100000, cols: 10}, budget());
  const output = fillRuleFormulaBindings([{formula, bindings: [{range: source, basis: {formula, anchor: source.start, host, target: host}, transforms: []}]}], geometry, [geometry.target!], budget());
  expect(output[0].bindings).toHaveLength(1);
  expect(readStructuralFormulaBinding(output[0].bindings[0], {row: 99999, col: 0}, budget())).toBe("=A100000>0");
});
