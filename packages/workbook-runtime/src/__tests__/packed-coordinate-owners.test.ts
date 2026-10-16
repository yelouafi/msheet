import {expect, it} from "vitest";
import {captureRangeValues} from "../features/capture-range-values";
import {prepareRangeTargets} from "../features/range-targets";
import {checkPasteSpecialContentOwnership} from "../features/paste-special-ownership";
import {validateMoveRangeOwners} from "../features/move-range-guards";
import {CellEditor, storedCells} from "../internal/cell-store";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("captures layered high-key values once and deduplicates overlapping ranges to merge anchors", () => {
  const row = 262144, authored = new CellEditor<AuthoredCell>(null), calculated = new CellEditor<CalculatedCell>(null);
  authored.set(row, 0, {content: {kind: "formula", formula: "=9"}});
  calculated.set(row, 0, {value: {kind: "number", value: 9}}); calculated.set(row, 1, {value: {kind: "number", value: 10}});
  const bounds = {topLeft: {row, col: 0}, bottomRight: {row, col: 1}};
  expect([...storedCells(captureRangeValues({cells: authored.finish().cells, calculated: calculated.finish().cells}, bounds, budget()))])
    .toEqual([[row, 0, {kind: "number", value: 9}], [row, 1, {kind: "number", value: 10}]]);
  const merge = {start: bounds.topLeft, end: bounds.bottomRight};
  expect(prepareRangeTargets([merge, merge], {rows: 1048576, cols: 16384}, budget(), {m: merge})).toEqual([{row, col: 0}]);
});

it("keeps high-key spill ownership complete for Paste Special and move source guards", () => {
  const row = 262144, anchor = {row, col: 0}, child = {row, col: 1}, calculated = new CellEditor<CalculatedCell>(null);
  calculated.set(row, 0, {value: null, spill: {kind: "anchor", height: 1, width: 2}});
  calculated.set(row, 1, {value: null, spill: {kind: "child", anchor}});
  const cells = calculated.finish().cells, sheet = {cells: null, calculated: cells, merges: {}};
  expect(checkPasteSpecialContentOwnership(sheet, [anchor, child, anchor], budget())).toBeUndefined();
  expect(() => checkPasteSpecialContentOwnership(sheet, [child], budget())).toThrow("complete destination spill");
  const source = {...sheet, id: "s", rows: 1048576, cols: 16384}, destination = {...source, id: "t", calculated: null};
  expect(() => validateMoveRangeOwners(source, destination, {topLeft: anchor, bottomRight: child}, {row: 0, col: 0}, budget(), {})).not.toThrow();
  expect(() => validateMoveRangeOwners(source, destination, {topLeft: child, bottomRight: child}, {row: 0, col: 0}, budget(), {})).toThrow("complete spill footprint");
});
