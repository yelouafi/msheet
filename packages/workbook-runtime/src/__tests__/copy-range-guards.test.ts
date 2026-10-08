import {expect, it} from "vitest";
import {validateCopyRangeOwners} from "../features/copy-range-guards";
import {CellEditor} from "../internal/cell-store";
import type {CalculatedCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const source = {rows: 1000000, cols: 100, merges: {}};
const destination = {...source, calculated: null};
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 1}}, start = {row: 5, col: 5};
it("guards merges in either source or destination, including blank covered cells", () => {
  const merge = {start: {row: 1, col: 1}, end: {row: 3, col: 3}};
  expect(() => validateCopyRangeOwners({...source, merges: {m: merge}}, destination, bounds, start, budget())).toThrow(/merged/);
  expect(() => validateCopyRangeOwners(source, {...destination, merges: {m: {start, end: {row: 8, col: 8}}}}, bounds, start, budget())).toThrow(/merged/);
  expect(() => validateCopyRangeOwners(source, {...destination, merges: {m: merge}}, bounds, start, budget())).not.toThrow();
});
it("protects the full generated Pivot footprint independently of stored result values", () => {
  const generated = {cells: null, regions: [{sheetId: "s", anchor: start, range: {start, end: {row: 999999, col: 6}}, height: 999995, width: 2}]};
  expect(() => validateCopyRangeOwners(source, {...destination, generated}, bounds, {row: 999998, col: 6}, budget())).toThrow(/Pivot/);
});
it("allows complete spill replacement and anchor-only writes, rejecting partial or orphaned children", () => {
  const editor = new CellEditor<CalculatedCell>(null);
  editor.set(5, 5, {value: null, spill: {kind: "anchor", height: 2, width: 2}});
  editor.set(6, 6, {value: null, spill: {kind: "child", anchor: start}});
  const target = {...destination, calculated: editor.finish().cells};
  expect(() => validateCopyRangeOwners(source, target, bounds, start, budget())).not.toThrow();
  const single = {topLeft: bounds.topLeft, bottomRight: bounds.topLeft};
  expect(() => validateCopyRangeOwners(source, target, single, start, budget())).not.toThrow();
  expect(() => validateCopyRangeOwners(source, target, single, {row: 6, col: 6}, budget())).toThrow(/complete/);
  const orphan = new CellEditor<CalculatedCell>(target.calculated); orphan.delete(5, 5);
  expect(() => validateCopyRangeOwners(source, {...target, calculated: orphan.finish().cells}, bounds, start, budget())).toThrow(/complete/);
});
it("checks a large empty destination without enumerating grid coordinates", () => {
  expect(() => validateCopyRangeOwners(source, destination,
    {topLeft: {row: 0, col: 0}, bottomRight: {row: 999999, col: 99}}, {row: 0, col: 0},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1, maxMaterializedCells: 1})))).not.toThrow();
});
