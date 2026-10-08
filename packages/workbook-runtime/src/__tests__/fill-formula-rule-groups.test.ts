import {expect, it} from "vitest";
import {translateFormulaReferences} from "@msheet/formula-language";
import {groupFilledFormulaRule} from "../features/fill-formula-rule-groups";
import {readStructuralFormulaBinding} from "../features/structural-formula-bindings";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
import type {StructuralFormulaBinding} from "../model/rule-formula-binding";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const host = {id: "s", name: "Sheet"};
const range = (row: number, col: number, endRow: number, endCol: number) =>
  ({start: {row, col}, end: {row: endRow, col: endCol}});

// Compare every covered cell with direct replay, independently of the partition
// boundaries chosen by the grouping algorithm. No cell may be omitted or doubled.
function verify(binding: StructuralFormulaBinding) {
  const groups = groupFilledFormulaRule({formula: binding.basis.formula, bindings: [binding]}, budget());
  for (let row = binding.range.start.row; row <= binding.range.end.row; row++)
    for (let col = binding.range.start.col; col <= binding.range.end.col; col++) {
      const owners = groups.filter(group => group.ranges.some(r => row >= r.start.row && row <= r.end.row && col >= r.start.col && col <= r.end.col));
      expect(owners, JSON.stringify({binding, row, col})).toHaveLength(1);
      const owner = owners[0], actual = readStructuralFormulaBinding(binding, {row, col}, budget());
      expect(translateFormulaReferences(owner.formula, row - owner.anchor.row, col - owner.anchor.col), JSON.stringify({binding, row, col})).toBe(actual);
      expect(translateFormulaReferences(actual, owner.anchor.row - row, owner.anchor.col - col), JSON.stringify({binding, row, col, owner})).toBe(owner.formula);
    }
}

it("matches cell-by-cell replay across two-dimensional copy and translation boundaries", () => {
  for (const formula of ["=AND(C3,A1)", "=SUM(C3:A1)", "=$A1+A$1+$A$1", '=IF(C3="A1",#REF!,Sheet!A1)', "=A1:C3"])
    for (const transforms of [[], ...(["row", "col"] as const).flatMap(axis => [
      [{kind: "copy" as const, axis, sourceIndex: 0}],
      [{kind: "copy" as const, axis, sourceIndex: 5}],
      [{kind: "translate" as const, axis, sourceStart: 0, destinationStart: 3}],
      [{kind: "translate" as const, axis, sourceStart: 3, destinationStart: 0}],
    ])]) {
      const coverage = range(0, 0, 6, 6), step = transforms[0];
      if (step?.kind === "translate") coverage.start[step.axis] = step.destinationStart;
      verify({range: coverage, basis: {formula, anchor: {row: 2, col: 2}, host, target: host}, transforms});
    }
});

it("retains errors introduced earlier in a copied formula history", () => {
  verify({range: range(0, 0, 6, 6), basis: {formula: "=C3+A1", anchor: {row: 2, col: 2}, host, target: host},
    transforms: [{kind: "copy", axis: "row", sourceIndex: 0}, {kind: "copy", axis: "col", sourceIndex: 4}]});
});

it("preserves upper coordinate boundaries", () => {
  const max = Number.MAX_SAFE_INTEGER;
  for (const formula of [`=A${max-1}`, `=A${max-1}:A${max-3}`, `=$A${max-1}+A$1`])
    for (const transforms of [[], [{kind: "copy" as const, axis: "row" as const, sourceIndex: max-4}],
      [{kind: "translate" as const, axis: "row" as const, sourceStart: max-6, destinationStart: max-4}]])
      verify({range: range(max-4, 0, max-1, 2), basis: {formula, anchor: {row: max-4, col: 0}, host, target: host}, transforms});
});

it("partitions a billion-by-billion coverage without enumerating cells", () => {
  const binding: StructuralFormulaBinding = {range: range(0, 0, 999999999, 999999999),
    basis: {formula: "=C3+A1", anchor: {row: 2, col: 2}, host, target: host}, transforms: []};
  const limited = createCalculationBudget(resolveCalculationLimits({maxCellReads: 100, maxMaterializedCells: 100}));
  const groups = groupFilledFormulaRule({formula: binding.basis.formula, bindings: [binding]}, limited);
  expect(groups).toHaveLength(2);
  expect(groups.reduce((sum, group) => sum + group.ranges.reduce((n, r) => n + (r.end.row-r.start.row+1)*(r.end.col-r.start.col+1), 0), 0)).toBe(1e18);
});

it("bounds exact replay of retained history without mutating its input", () => {
  const binding: StructuralFormulaBinding = {range: range(0, 0, 100, 100),
    basis: {formula: "=C3+A1", anchor: {row: 2, col: 2}, host, target: host},
    transforms: [{kind: "copy", axis: "row", sourceIndex: 0}, {kind: "copy", axis: "col", sourceIndex: 4}]};
  const before = JSON.stringify(binding);
  expect(() => groupFilledFormulaRule({formula: binding.basis.formula, bindings: [binding]},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 10})))).toThrow("maxCellReads");
  expect(JSON.stringify(binding)).toBe(before);
});
