import {expect, it} from "vitest";
import {validateFillRangeOwners} from "../features/fill-range-guards";
import {prepareFillRangeGeometry} from "../features/fill-range-geometry";
import {CellEditor} from "../internal/cell-store";
import type {CalculatedCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const sheet = {rows: 1000000, cols: 100, merges: {}, calculated: null};
const geometry = prepareFillRangeGeometry({start: {row: 0, col: 0}, end: {row: 3, col: 1}}, "down", sheet, budget());
const lanes = [0, 1].map(col => ({topLeft: {row: 1, col}, bottomRight: {row: 2, col}}));
it("accepts a complete spill covered by multiple series lanes and rejects a skipped hole", () => {
  const editor = new CellEditor<CalculatedCell>(null);
  editor.set(1, 0, {value: null, spill: {kind: "anchor", height: 2, width: 2}});
  editor.set(2, 1, {value: null, spill: {kind: "child", anchor: {row: 1, col: 0}}});
  const target = {...sheet, calculated: editor.finish().cells};
  expect(() => validateFillRangeOwners(target, geometry, lanes, budget())).not.toThrow();
  expect(() => validateFillRangeOwners(target, geometry, [lanes[1]], budget())).toThrow("complete");
  expect(() => validateFillRangeOwners(target, geometry, [{topLeft: {row: 1, col: 0}, bottomRight: {row: 1, col: 0}}], budget())).not.toThrow();
  const orphan = new CellEditor<CalculatedCell>(target.calculated); orphan.delete(1, 0);
  expect(() => validateFillRangeOwners({...target, calculated: orphan.finish().cells}, geometry, lanes, budget())).toThrow("orphaned");
});
it("guards source and successful target merges while allowing skipped destinations", () => {
  const sourceMerge = {start: {row: 0, col: 0}, end: {row: 0, col: 1}};
  expect(() => validateFillRangeOwners({...sheet, merges: {m: sourceMerge}}, geometry, lanes, budget())).toThrow("source");
  const target = {...sheet, merges: {m: {start: {row: 3, col: 0}, end: {row: 3, col: 1}}}};
  expect(() => validateFillRangeOwners(target, geometry, lanes, budget())).not.toThrow();
  expect(() => validateFillRangeOwners(target, geometry, [geometry.target!], budget())).toThrow("destination");
  expect(() => validateFillRangeOwners({...sheet, merges: {m: sourceMerge}}, geometry, [], budget())).not.toThrow();
});
it("protects blank generated Pivot cells using region ownership", () => {
  const start = {row: 2, col: 1};
  const target = {...sheet, generated: {cells: null, regions: [{sheetId: "s", anchor: start,
    range: {start, end: {row: 999999, col: 1}}, height: 999998, width: 1}]}};
  expect(() => validateFillRangeOwners(target, geometry, lanes, budget())).toThrow("Pivot");
  expect(() => validateFillRangeOwners(target, geometry, [lanes[0]], budget())).not.toThrow();
});
it("checks million-row empty regions without enumerating their cells", () => {
  const plan = prepareFillRangeGeometry({start: {row: 0, col: 0}, end: {row: 999999, col: 99}}, "down", sheet, budget());
  expect(() => validateFillRangeOwners(sheet, plan, [plan.target!],
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1, maxMaterializedCells: 1})))).not.toThrow();
});
