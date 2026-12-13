import { expect, it } from "vitest";
import type { AuthoredCell, AuthoredTable } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { CellShift } from "../internal/cell-shift";
import { cellShiftAxisProjection } from "../internal/cell-shift-axis-projection";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { prepareCellShiftTable } from "../features/cell-shift-table";
import { prepareCellShiftTableOwners } from "../prepare-cell-shift-table-owners";
import { prepareCellShiftTableFormulas } from "../features/cell-shift-table-formulas";
import { prepareCellShiftTableCells } from "../features/cell-shift-table-cells";
import { prepareCellShiftPositions } from "../features/cell-shift-positions";
import { prepareCellShiftCellReferences } from "../features/cell-shift-cell-references";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const host = {id: "s", name: "Sheet1"};
const table = ownData<AuthoredTable>({id: "t", sheetId: "s", name: "Sales", hasHeaders: true, showTotals: true,
  range: {start: {row: 3, col: 5}, end: {row: 8, col: 7}},
  columns: [{id: "a", name: "Amount", index: 0}, {id: "b", name: "Product", index: 1,
    calculatedFormula: "=[@Amount]*2", calculatedFormulaOverrides: {5: true, 6: true},
    totalOverride: {kind: "literal", input: "9", value: {kind: "number", value: 9}}, total: {function: "sum"}},
  {id: "c", name: "Tax", index: 2}],
  filter: {hiddenRows: {}, criteria: {5: {type: "greaterThan", value: 1}, 7: {type: "greaterThan", value: 10}}, sort: {kind: "value", col: 7, order: "asc"}}});

it("moves and grows contained tables without renaming surviving columns or moving other tables", () => {
  const other = ownData({...table, id: "other", name: "Other", range: {start: {row: 12, col: 5}, end: {row: 17, col: 7}}});
  const foreign = ownData({...table, id: "foreign", sheetId: "other", name: "Foreign"});
  const source = ownData({t: table, other, foreign});
  const result = prepareCellShiftTableOwners(source, "s", new CellShift("insert", "col", 20, 6, 1, 3, 8), 1, budget());
  expect(result.tables.t.range.end.col).toBe(8);
  expect(result.tables.t.columns.map(column => [column.id, column.name, column.index])).toEqual([
    ["a", "Amount", 0], ["column-1", "Column2", 1], ["b", "Product", 2], ["c", "Tax", 3]]);
  expect(result.tables.t.filter).toMatchObject({criteria: {5: {type: "greaterThan"}, 8: {type: "greaterThan"}}, sort: {col: 8}});
  expect(result.tables.other).toBe(other); expect(result.tables.foreign).toBe(foreign);
  expect(result.nextTableColumn).toBe(2);
  const boundary = prepareCellShiftTable(table, new CellShift("insert", "col", 20, 5, 2, 3, 8), [], budget());
  expect(boundary.table?.range).toEqual({start: {row: 3, col: 7}, end: {row: 8, col: 9}});
  expect(boundary.table?.columns).toEqual(table.columns);
});

it("preserves row overrides and retires deleted column identities, header roles and total roles", () => {
  const inserted = prepareCellShiftTable(table, new CellShift("insert", "row", 20, 5, 2, 5, 7), [], budget()).table!;
  expect(inserted.columns[1].calculatedFormulaOverrides).toEqual({7: true, 8: true});
  const header = prepareCellShiftTable(table, new CellShift("delete", "row", 20, 3, 3, 5, 7), [], budget()).table!;
  expect(header.hasHeaders).toBe(false); expect(header.columns[1].calculatedFormulaOverrides).toEqual({3: true});
  const totals = prepareCellShiftTable(table, new CellShift("delete", "row", 20, 8, 1, 5, 7), [], budget()).table!;
  expect(totals.showTotals).toBe(false); expect(totals.columns[1].totalOverride).toBe(table.columns[1].totalOverride);
  const removed = prepareCellShiftTableOwners({t: table}, "s", new CellShift("delete", "col", 20, 6, 2, 3, 8), 1, budget());
  expect(removed.tables.t.columns).toEqual([table.columns[0]]);
  expect(removed.removed).toEqual([{table, columns: table.columns.slice(1), entireTable: false}]);
  const all = prepareCellShiftTableOwners({t: table}, "s", new CellShift("delete", "col", 20, 0, 20, 3, 8), 1, budget());
  expect(all.tables).toEqual({}); expect(all.removed[0]).toEqual({table, columns: table.columns, entireTable: true});
});

it("rejects torn tables, overflow and identity collisions without changing source definitions", () => {
  expect(() => prepareCellShiftTable(table, new CellShift("insert", "col", 20, 6, 1, 3, 7), [{id: "new"}], budget())).toThrow("split");
  expect(() => prepareCellShiftTable(table, new CellShift("insert", "col", 8, 6, 1, 3, 8), [{id: "new"}], budget())).toThrow("discard");
  expect(() => prepareCellShiftTable(table, new CellShift("insert", "col", 20, 6, 1, 3, 8), [{id: "b"}], budget())).toThrow("distinct");
  const existing = ownData({...table, columns: [{...table.columns[0], id: "column-1"}, ...table.columns.slice(1)]});
  expect(() => prepareCellShiftTableOwners({t: existing}, "s", new CellShift("insert", "col", 20, 6, 1, 3, 8), 1, budget())).toThrow("already exists");
  expect(() => prepareCellShiftTableOwners({t: table}, "s", new CellShift("insert", "col", 20, 6, 1, 3, 8), 1, budget({maxMaterializedCells: 1}))).toThrow("Calculation limit");
  expect(table.columns[1].calculatedFormulaOverrides).toEqual({5: true, 6: true});
});

it("handles full-lane deletion and maximum-safe fixed dimensions without pretending the sheet grows", () => {
  const shift = new CellShift("insert", "col", Number.MAX_SAFE_INTEGER, 6, 1, 3, 8);
  expect(prepareCellShiftTable(table, shift, [{id: "new"}], budget()).table?.range.end.col).toBe(8);
  const axis = cellShiftAxisProjection(shift);
  expect(axis.nextSize).toBe(Number.MAX_SAFE_INTEGER);
  expect(axis.mapIndex(Number.MAX_SAFE_INTEGER - 1)).toBeNull();
  expect(() => axis.mapIndex(Number.MAX_SAFE_INTEGER)).toThrow("outside");
  expect(cellShiftAxisProjection(new CellShift("delete", "row", 10, 0, 10, 0, 0)).mapInterval(0, 9)).toBeNull();
});

it("rewrites table references independently of lane placement and picks a surviving template donor", () => {
  const source = ownData<AuthoredTable>({...table, range: {start: {row: 3, col: 1}, end: {row: 10, col: 1}}, columns: [{id: "a", name: "Amount", index: 0,
    calculatedFormula: "=B5+$C$5", total: {function: "none", customFormula: "=SUM(B5:B10)"}, totalOverride: {kind: "formula", formula: "=B11"}}], filter: undefined});
  const shift = new CellShift("delete", "row", 20, 4, 2, 1, 1);
  const geometry = prepareCellShiftTable(source, shift, [], budget()).table!;
  const result = prepareCellShiftTableFormulas(source, geometry, host, host, shift, budget());
  expect(result.columns[0]).toMatchObject({calculatedFormula: "=B5+$C$5", total: {customFormula: "=SUM(B5:B8)"}, totalOverride: {formula: "=B9"}});
  const outside = ownData({...source, range: {start: {row: 3, col: 3}, end: {row: 10, col: 3}}});
  expect(prepareCellShiftTableFormulas(outside, outside, host, host, shift, budget()).columns[0].calculatedFormula).toBe("=#REF!+$C$5");
  const foreign = ownData({...source, sheetId: "other", columns: [{...source.columns[0], calculatedFormula: "=Sheet1!B5+B5"}]});
  expect(prepareCellShiftTableFormulas(foreign, foreign, {id: "other", name: "Other"}, host, shift, budget()).columns[0].calculatedFormula).toBe("=#REF!+B5");
});

it("fills only inserted body cells and retains surviving instances, blanks and metadata outside the lane", () => {
  const source = ownData<AuthoredTable>({id: "t", sheetId: "s", name: "T", hasHeaders: true,
    range: {start: {row: 0, col: 1}, end: {row: 8, col: 1}}, columns: [{id: "c", index: 0, name: "C", calculatedFormula: "=A6"}]});
  const editor = new CellEditor<AuthoredCell>(null);
  for (let row = 1; row <= 8; row++) editor.set(row, 1, {content: {kind: "formula", formula: `=A${row + 5}`}, format: {bold: true}});
  editor.set(3, 1, {content: {kind: "literal", input: "", value: null}});
  const cells = editor.finish().cells, shift = new CellShift("insert", "row", 30, 5, 1, 1, 1);
  const moved = prepareCellShiftPositions(cells, shift, budget()).cells;
  const rewritten = prepareCellShiftCellReferences(moved, host.name, host, shift, budget()).cells;
  const geometry = prepareCellShiftTable(source, shift, [], budget()).table!;
  const formulas = prepareCellShiftTableFormulas(source, geometry, host, host, shift, budget());
  const result = prepareCellShiftTableCells(source, formulas, rewritten, host.id, shift, budget());
  expect(readStoredCell(result.cells, 5, 1)).toMatchObject({value: {content: {formula: "=A10"}}});
  expect(readStoredCell(result.cells, 6, 1)).toMatchObject({value: {content: {formula: "=A10"}, format: {bold: true}}});
  expect(readStoredCell(result.cells, 3, 1)).toMatchObject({value: {content: {input: "", value: null}}});
  expect(result.table.columns[0].calculatedFormulaOverrides).toEqual({3: true, 6: true, 7: true, 8: true, 9: true});
  const outside = ownData({...source, range: {start: {row: 0, col: 3}, end: {row: 8, col: 3}}});
  const untouched = prepareCellShiftTableCells(outside, outside, null, host.id, shift, budget());
  expect(untouched.cells).toBeNull(); expect(untouched.changes).toEqual([]);
});
