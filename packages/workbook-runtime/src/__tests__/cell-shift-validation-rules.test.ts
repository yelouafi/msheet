import { expect, it } from "vitest";
import type { SelectionRange } from "@msheet/core/types";
import type { AuthoredDataValidationRule } from "../model/workbook";
import { CellShift } from "../internal/cell-shift";
import { prepareCellShiftRuleRanges } from "../features/cell-shift-rule-ranges";
import { prepareCellShiftValidationRules } from "../features/cell-shift-validation-rules";
import { readStructuralFormulaBinding } from "../features/structural-formula-bindings";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Data"}, foreign = {id: "other", name: "Other"};
const contains = (ranges: readonly SelectionRange[], row: number, col: number) => ranges.some(range =>
  row >= range.start.row && row <= range.end.row && col >= range.start.col && col <= range.end.col);
const base: AuthoredDataValidationRule = {id: "r", ranges: [{start: {row: 1, col: 1}, end: {row: 6, col: 6}}],
  condition: {kind: "customFormula", formula: "=$B$5>0", formulaAnchor: {row: 1, col: 1}}, allowBlank: false, invalidBehavior: "reject"};

it("matches a cell-by-cell ownership oracle for both axes and all small-grid insertion/deletion boundaries", () => {
  const inputs = [base.ranges, [base.ranges[0], {start: {row: 0, col: 3}, end: {row: 7, col: 4}}],
    [{start: {row: 1, col: 1}, end: {row: 2, col: 6}}, {start: {row: 3, col: 2}, end: {row: 6, col: 5}}]];
  for (const ranges of inputs) for (const axis of ["row", "col"] as const) for (const kind of ["insert", "delete"] as const)
    for (let index = 0; index < 8; index++) for (const count of new Set([1, 8 - index])) {
      const shift = new CellShift(kind, axis, 8, index, count, 2, 4), other = axis === "row" ? "col" : "row";
      const expected = new Set<string>();
      for (let row = 0; row < 8; row++) for (let col = 0; col < 8; col++) {
        if (!contains(ranges, row, col)) continue;
        const point = {row, col};
        if (point[other] >= 2 && point[other] <= 4 && point[axis] >= index) {
          if (kind === "delete" && point[axis] < index + count) continue;
          point[axis] += kind === "insert" ? count : -count;
          if (point[axis] >= 8) continue;
        }
        expected.add(`${point.row}:${point.col}`);
      }
      if (kind === "insert") for (let across = 2; across <= 4; across++) {
        const before = {row: 0, col: 0, [axis]: index - 1, [other]: across}, after = {...before, [axis]: index};
        if (!contains(ranges, before.row, before.col) || !contains(ranges, after.row, after.col)) continue;
        for (let along = index; along < index + count; along++) {
          const point = {...after, [axis]: along}; expected.add(`${point.row}:${point.col}`);
        }
      }
      const actual = prepareCellShiftRuleRanges(ranges, shift, budget());
      // This oracle checks coverage, including insertions that overflow cells.
      // Keep its predicate independent of references that such edits can lose.
      const formulaRule = prepareCellShiftValidationRules(ownData([{...base, ranges,
        condition: {...base.condition, kind: "customFormula", formula: "=1", formulaAnchor: {row: 1, col: 1}}}]), host, host, shift, budget())!;
      for (let row = 0; row < 8; row++) for (let col = 0; col < 8; col++) {
        expect(contains(actual, row, col)).toBe(expected.has(`${row}:${col}`));
        expect(contains(formulaRule[0]?.ranges ?? [], row, col)).toBe(expected.has(`${row}:${col}`));
      }
    }
});

it("keeps historical operands, foreign coverage and deleted list-source tombstones", () => {
  const shift = new CellShift("delete", "row", 10, 2, 1, 1, 2);
  const rules = prepareCellShiftValidationRules(ownData([base]), host, host, shift, budget())!;
  const cell = {row: 5, col: 1}, slot = rules[0].formulaBindings![0];
  const binding = slot.bindings.find(binding => contains([binding.range], cell.row, cell.col))!;
  expect(readStructuralFormulaBinding(binding, cell, budget())).toBe("=$B$4>0");
  const outside = prepareCellShiftValidationRules(ownData([base]), foreign, host, shift, budget())!;
  expect(outside[0].ranges).toEqual(base.ranges);
  expect(readStructuralFormulaBinding(outside[0].formulaBindings![0].bindings[0], {row: 1, col: 1}, budget())).toBe("=$B$5>0");
  const list: AuthoredDataValidationRule = {...base, condition: {kind: "list", source: {kind: "range", sheetId: host.id,
    range: {start: {row: 2, col: 1}, end: {row: 2, col: 2}}}}};
  const deleted = prepareCellShiftValidationRules(ownData([list]), foreign, host, shift, budget())!;
  expect(deleted[0].condition).toMatchObject({source: {broken: {code: "deletedRange"}}});
  const again = prepareCellShiftValidationRules(deleted, foreign, host, new CellShift("insert", "row", 10, 2, 1, 1, 2), budget())!;
  expect(again[0].condition).toEqual(deleted[0].condition);
  expect(again[0].ranges).toEqual(base.ranges);
});

it("keeps billion-cell coverage bounded and fails within the preparation budget", () => {
  const ranges = [{start: {row: 0, col: 0}, end: {row: 999999999, col: 0}}];
  expect(prepareCellShiftRuleRanges(ranges, new CellShift("delete", "row", 1000000000, 2, 1, 0, 0),
    budget({maxMaterializedCells: 100, maxCellReads: 100}))).toEqual([{start: {row: 0, col: 0}, end: {row: 999999998, col: 0}}]);
  expect(() => prepareCellShiftValidationRules(ownData([base]), host, host, new CellShift("insert", "row", 10, 2, 1, 1, 2),
    budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});
