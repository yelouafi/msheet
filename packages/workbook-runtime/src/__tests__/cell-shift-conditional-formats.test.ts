import { expect, it } from "vitest";
import type { AuthoredConditionalFormatRule } from "../model/workbook";
import { CellShift } from "../internal/cell-shift";
import { prepareCellShiftConditionalFormats } from "../features/cell-shift-conditional-formats";
import { readPivotThresholdFormulaProgram } from "../features/pivot-formula-program";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "r", name: "Report"}, target = {id: "d", name: "Data"};
const pivots = {p: {sheetId: host.id, anchor: {row: 5, col: 1}}};
const scope = {kind: "pivotTableValues" as const, pivotTableId: "p", measureId: "sum"};

it("rewrites every threshold operand while retaining empty semantic coverage and ordinary neighbors", () => {
  const scoped: AuthoredConditionalFormatRule = {id: "scoped", priority: 0, ranges: [], scope, formulaAnchor: {row: 1, col: 1},
    condition: {type: "dataBar", color: "#0000ff", min: {type: "formula", value: {kind: "formula", formula: "=Data!$B$4"}},
      max: {type: "formula", value: {kind: "formula", formula: "=Data!$B$8"}}}, format: {}};
  const ordinary: AuthoredConditionalFormatRule = {id: "ordinary", priority: 1,
    ranges: [{start: {row: 1, col: 0}, end: {row: 7, col: 2}}], condition: {type: "formula", formula: "=Data!$B$8>0"}, format: {italic: true}};
  const next = prepareCellShiftConditionalFormats([scoped, ordinary], host, target,
    new CellShift("delete", "row", 30, 3, 1, 1, 1), pivots, pivots, budget())!;
  expect(next.map(rule => rule.id)).toEqual(["scoped", "ordinary"]);
  expect(next[0].ranges).toEqual([]); expect(next[0].scope).toEqual(scope); expect(next[1].ranges).toEqual(ordinary.ranges);
  expect(next[0].pivotFormulas!.slots.map(slot => readPivotThresholdFormulaProgram(slot.program, budget()).formula)).toEqual(["=#REF!", "=Data!$B$7"]);
  expect(next[0].condition).toEqual({type: "dataBar", color: "#0000ff",
    min: {type: "formula", value: {kind: "formula", formula: "=#REF!"}},
    max: {type: "formula", value: {kind: "formula", formula: "=Data!$B$7"}}});
  expect(next[1].condition).toEqual({type: "formula", formula: "=Data!$B$7>0"});
  expect(next[1].formulaBindings).toHaveLength(1);
  expect(scoped.pivotFormulas).toBeUndefined();
});

it("retains formula-free semantic owners and rejects missing placements or bounded-work exhaustion", () => {
  const rule: AuthoredConditionalFormatRule = {id: "r", priority: 0, ranges: [], scope, formulaAnchor: {row: 1, col: 1},
    condition: {type: "cellValue", operator: "greaterThan", value: 0}, format: {bold: true}};
  const shift = new CellShift("delete", "row", 30, 1, 1, 1, 2), moved = {p: {...pivots.p, anchor: {row: 4, col: 1}}};
  expect(prepareCellShiftConditionalFormats([rule], host, host, shift, pivots, moved, budget())).toEqual([rule]);
  expect(() => prepareCellShiftConditionalFormats([rule], host, host, shift, pivots, {}, budget())).toThrow("owners");
  expect(() => prepareCellShiftConditionalFormats([rule, {...rule, id: "second"}], host, host, shift, pivots, moved,
    budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
});
