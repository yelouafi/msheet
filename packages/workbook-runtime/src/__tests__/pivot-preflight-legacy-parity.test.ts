import {expect, it} from "vitest";
import {preparePivotPlacement, type PlacedRegion} from "../features/pivot-placement";
import {preparePivotDependencyOrder} from "../features/pivot-dependencies";
import {CellEditor} from "../internal/cell-store";
import {createCalculationBudget, DEFAULT_CALCULATION_LIMITS} from "../model/calculation-limits";
import type {AuthoredCell, CalculatedCell} from "../model/workbook";
const sheetId = "sheet-1", sourceId = "source-1", target = "pivot-table-target", active = "pivot-table-active", proposed = "pivot-table-proposed";
const budget = () => createCalculationBudget(DEFAULT_CALCULATION_LIMITS);
const range = {start: {row: 10, col: 0}, end: {row: 11, col: 1}};
it("allows the original in-grid anchor to grow its result and rejects an out-of-grid anchor", () => {
  const input = {pivotId: target, sheetId, anchor: {row: 99, col: 19}, layout: {width: 3, height: 4}, sheet: {gridRows: 100, gridCols: 20, cells: null, merges: {}}, calculatedCells: null,
    source: {id: sourceId, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}}, tables: [], pivots: []};
  expect(preparePivotPlacement({...input, budget: budget()})).toEqual({status: "prepared", gridRows: 103, gridCols: 22, region: {sheetId, anchor: {row: 99, col: 19}, range: {start: {row: 99, col: 19}, end: {row: 102, col: 21}}, width: 3, height: 4}});
  expect(preparePivotPlacement({...input, anchor: {row: 100, col: 19}, budget: budget()})).toMatchObject({status: "rejected", code: "destinationOutOfBounds"});
  expect(input.sheet).toEqual({gridRows: 100, gridCols: 20, cells: null, merges: {}});
});
it("preserves the original deterministic precedence across simultaneously overlapping blockers", () => {
  const authored = new CellEditor<AuthoredCell>(null), calculated = new CellEditor<CalculatedCell>(null);
  authored.set(10, 0, {content: {kind: "formula", formula: "=SEQUENCE(2,2)"}}); calculated.set(10, 0, {value: null, spill: {kind: "anchor", width: 2, height: 2}});
  const input: Parameters<typeof preparePivotPlacement>[0] = {pivotId: target, sheetId, anchor: {row: 10, col: 0}, layout: {width: 2, height: 2},
    sheet: {gridRows: 100, gridCols: 20, cells: authored.finish().cells, merges: {"10,0": {start: {row: 10, col: 0}, end: {row: 10, col: 1}}}}, calculatedCells: calculated.finish().cells,
    source: {id: sourceId, sheetId, range}, tables: [{id: "table-1", sheetId, range}], pivots: [{id: active, sheetId, range}, {id: proposed, sheetId, range}]};
  const preflight = (pivots: readonly PlacedRegion[] = input.pivots) => preparePivotPlacement({...input, pivots, budget: budget()});
  expect(preflight()).toMatchObject({code: "pivotCollision", blocking: {kind: "source", id: sourceId}});
  const movedSource = {...input, source: {id: sourceId, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}}};
  // Each new scoped input removes only the previously selected blocker.
  expect(preparePivotPlacement({...movedSource, budget: budget()})).toMatchObject({code: "pivotCollision", blocking: {kind: "merge"}});
  const noMerge = {...movedSource, sheet: {...input.sheet!, merges: {}}};
  expect(preparePivotPlacement({...noMerge, budget: budget()})).toMatchObject({code: "pivotCollision", blocking: {kind: "table", id: "table-1"}});
  const noTable = {...noMerge, tables: []};
  expect(preparePivotPlacement({...noTable, budget: budget()})).toMatchObject({code: "pivotCollision", blocking: {kind: "pivot", id: active}});
  expect(preparePivotPlacement({...noTable, pivots: [{id: proposed, sheetId, range}], budget: budget()})).toMatchObject({code: "pivotCollision", blocking: {kind: "pivot", id: proposed}});
  expect(preparePivotPlacement({...noTable, pivots: [], budget: budget()})).toMatchObject({code: "pivotCollision", blocking: {kind: "spill"}});
  const cells = new CellEditor<AuthoredCell>(null); cells.set(10, 0, {content: {kind: "literal", input: "Blocked", value: "Blocked"}});
  const noSpill = {...noTable, pivots: [], calculatedCells: null, sheet: {...noTable.sheet, cells: cells.finish().cells}};
  expect(preparePivotPlacement({...noSpill, budget: budget()})).toMatchObject({code: "pivotCollision", blocking: {kind: "cell"}});
  expect(preparePivotPlacement({...noSpill, sheet: {...noSpill.sheet, cells: null}, budget: budget()})).toMatchObject({status: "prepared", region: {range}});
});
it("excludes the original retired active output without excluding its proposed replacement from cycle checks", () => {
  const source = {sheet: sheetId, top: 0, bottom: 0, left: 0, right: 0}, output = {...source, left: 1, right: 1}, pivotId = "pivot-table-1";
  const formulas = [{id: "sheet-1!0,0", output: source, reads: [output]}];
  const check = (proposedOutput: typeof output | null) => preparePivotDependencyOrder({formulas, pivots: [{id: pivotId, source, output: proposedOutput}], budget: budget()});
  expect(check(output)).toMatchObject({status: "rejected", code: "pivotDependencyCycle", cycle: [pivotId, pivotId]});
  expect(check(null)).toMatchObject({status: "prepared", order: [pivotId], dependencies: {[pivotId]: []}});
  expect(check({...output})).toMatchObject({status: "rejected", code: "pivotDependencyCycle", cycle: [pivotId, pivotId]});
});
