import {expect, it} from "vitest";
import {validateMoveRangeOwners as validateOwners} from "../features/move-range-guards";
import {CellEditor} from "../internal/cell-store";
import type {CalculatedCell} from "../model/workbook";
import {createCalculationBudget, resolveCalculationLimits} from "../model/calculation-limits";
const budget = () => createCalculationBudget(resolveCalculationLimits());
const empty = {id: "s", rows: 1_000_000, cols: 100, merges: {}, calculated: null};
const validateMoveRangeOwners = (...args: [Parameters<typeof validateOwners>[0], Parameters<typeof validateOwners>[1],
  Parameters<typeof validateOwners>[2], Parameters<typeof validateOwners>[3], Parameters<typeof validateOwners>[4]]) => validateOwners(...args, {});
const bounds = {topLeft: {row: 0, col: 0}, bottomRight: {row: 1, col: 1}}, start = {row: 5, col: 5};

it("rejects source table containers while allowing destination table writes to settle separately", () => {
  const range = {start: {row: 2, col: 2}, end: {row: 5, col: 4}}, tables = {table: {sheetId: "s", range}};
  for (const cell of [{row: 2, col: 2}, {row: 3, col: 3}, {row: 5, col: 4}])
    expect(() => validateOwners(empty, empty, {topLeft: cell, bottomRight: cell}, start, budget(), tables)).toThrow(/source.*table/);
  expect(() => validateOwners(empty, empty, {topLeft: range.start, bottomRight: range.end}, start, budget(), tables)).toThrow(/source.*table/);
  expect(() => validateOwners(empty, empty, bounds, range.start, budget(), tables)).not.toThrow();
  expect(() => validateOwners(empty, {...empty, id: "t"}, {topLeft: range.start, bottomRight: range.end}, start, budget(),
    {table: {...tables.table, sheetId: "t"}})).not.toThrow();
});

it("permits moves only wholly within one filter body, independent of criteria or visibility", () => {
  const source = {...empty, filters: {first: {range: {start: {row: 0, col: 80}, end: {row: 2, col: 90}}, hasHeaders: true},
    second: {range: {start: {row: 999_999, col: 10}, end: {row: 1, col: 1}}, hasHeaders: true, hasTotals: true}}};
  const body = {topLeft: {row: 500_000, col: 5}, bottomRight: {row: 500_000, col: 5}};
  expect(() => validateOwners(source, source, body, start, budget(), {})).not.toThrow();
  for (const point of [{row: 1, col: 5}, {row: 999_999, col: 5}, {row: 500_000, col: 11}]) {
    expect(() => validateOwners(source, source, body, point, budget(), {})).toThrow(/same filter body/);
    expect(() => validateOwners(source, source, {topLeft: point, bottomRight: point}, body.topLeft, budget(), {})).toThrow(/same filter body/);
  }
  expect(() => validateOwners(source, {...empty, id: "t"}, body, start, budget(), {})).toThrow(/cross-sheet/);
  expect(() => validateOwners({...empty, id: "t"}, source, body, start, budget(), {})).toThrow(/cross-sheet/);
  expect(() => validateOwners(source, source, {topLeft: {row: 0, col: 20}, bottomRight: {row: 0, col: 20}}, {row: 0, col: 21}, budget(), {})).not.toThrow();
  expect(() => validateOwners(source, source, body, start,
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})), {})).toThrow(/maxCellReads/);
});

it("requires a whole source spill even when only its anchor is selected or its children are blank", () => {
  const editor = new CellEditor<CalculatedCell>(null);
  editor.set(0, 0, {value: null, spill: {kind: "anchor", height: 2, width: 2}});
  editor.set(1, 1, {value: null, spill: {kind: "child", anchor: {row: 0, col: 0}}});
  const source = {...empty, calculated: editor.finish().cells};
  expect(() => validateMoveRangeOwners(source, empty, bounds, start, budget())).not.toThrow();
  for (const cell of [bounds.topLeft, bounds.bottomRight])
    expect(() => validateMoveRangeOwners(source, empty, {topLeft: cell, bottomRight: cell}, start, budget())).toThrow(/complete spill/);
  const orphan = new CellEditor<CalculatedCell>(source.calculated); orphan.delete(0, 0);
  expect(() => validateMoveRangeOwners({...source, calculated: orphan.finish().cells}, empty, bounds, start, budget())).toThrow(/complete spill/);
});

it("protects empty generated source and destination footprints independently of displayed cells", () => {
  const generated = {cells: null, regions: [{sheetId: "s", anchor: {row: 0, col: 0},
    range: {start: {row: 0, col: 0}, end: {row: 999_999, col: 1}}, height: 1_000_000, width: 2}]};
  const range = {topLeft: {row: 999_998, col: 1}, bottomRight: {row: 999_999, col: 1}};
  expect(() => validateMoveRangeOwners({...empty, generated}, empty, range, start, budget())).toThrow(/source.*Pivot/);
  expect(() => validateMoveRangeOwners(empty, {...empty, generated}, bounds, {row: 999_998, col: 0}, budget())).toThrow(/destination.*Pivot/);
});

it("retains merge and partial destination spill guards and bounds sparse validation", () => {
  const source = {...empty, merges: {m: {start: bounds.topLeft, end: bounds.bottomRight}}};
  expect(() => validateMoveRangeOwners(source, empty, bounds, start, budget())).toThrow(/merged/);
  const editor = new CellEditor<CalculatedCell>(null);
  editor.set(5, 5, {value: null, spill: {kind: "anchor", height: 2, width: 2}});
  editor.set(6, 6, {value: null, spill: {kind: "child", anchor: start}});
  const target = {...empty, calculated: editor.finish().cells};
  expect(() => validateMoveRangeOwners(empty, target, {topLeft: bounds.topLeft, bottomRight: bounds.topLeft}, {row: 6, col: 6}, budget())).toThrow(/complete overwritten/);
  expect(() => validateMoveRangeOwners(empty, empty, {topLeft: {row: 0, col: 0}, bottomRight: {row: 999_999, col: 99}}, {row: 0, col: 0},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1, maxMaterializedCells: 1})))).not.toThrow();
  expect(() => validateMoveRangeOwners({...empty, calculated: target.calculated}, empty,
    {topLeft: start, bottomRight: {row: 6, col: 6}}, {row: 10, col: 10},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow(/maxCellReads/);
});
