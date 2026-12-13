import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { prepareTableRowResize } from "../features/table-row-resize";
import { prepareTableRowResizeCells } from "../features/table-row-resize-cells";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const table = ownData<SpreadsheetTable>({id: "t", name: "T", sheetId: "s", hasHeaders: true, showTotals: true,
  range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, columns: [{id: "a", index: 0, name: "A"},
    {id: "b", index: 1, name: "B", calculatedFormula: "=A2*2", calculatedFormulaOverrides: {2: true}, total: {function: "sum"}}]});
const resize = (rows: number, source = table) => prepareTableRowResize(source, rows, {rows: 100, cols: 20}, budget()).table;
function fixture() {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(1, 1, {content: {kind: "formula", formula: "=A2*2"}});
  editor.set(2, 1, {content: {kind: "literal", input: "99", value: {kind: "number", value: 99}}});
  editor.set(3, 0, {content: {kind: "literal", input: "Total", value: "Total"}});
  editor.set(3, 1, {content: {kind: "formula", formula: "=SUBTOTAL(109,T[B])"}, format: {bold: true}});
  editor.set(4, 1, {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}, format: {bgColor: "#ff0000"}});
  return editor.finish().cells;
}

it("clears displaced totals, fills newly admitted rows and retains outside content as explicit overrides", () => {
  const cells = fixture();
  const result = prepareTableRowResizeCells(table, resize(4), cells, "preserve", budget());
  expect(readStoredCell(result.cells, 3, 0)).toEqual({present: false});
  expect(readStoredCell(result.cells, 3, 1)).toMatchObject({value: {content: {formula: "=A4*2"}, format: {bold: true}}});
  expect(readStoredCell(result.cells, 4, 1)).toEqual(readStoredCell(cells, 4, 1));
  expect(result.table.columns[1].calculatedFormulaOverrides).toEqual({2: true, 4: true});
  expect(readStoredCell(result.cells, 1, 1)).toEqual(readStoredCell(cells, 1, 1));
  expect(readStoredCell(cells, 3, 1)).toMatchObject({value: {content: {formula: "=SUBTOTAL(109,T[B])"}}});
});

it("can explicitly replace newly admitted content without replacing existing body overrides", () => {
  const cells = fixture();
  const result = prepareTableRowResizeCells(table, resize(4), cells, "replace", budget());
  expect(readStoredCell(result.cells, 4, 1)).toMatchObject({value: {content: {formula: "=A5*2"}, format: {bgColor: "#ff0000"}}});
  expect(readStoredCell(result.cells, 2, 1)).toEqual(readStoredCell(cells, 2, 1));
  expect(result.table.columns[1].calculatedFormulaOverrides).toEqual({2: true});
});

it("retains released body inputs and clears only the old total when shrinking", () => {
  const cells = fixture();
  const result = prepareTableRowResizeCells(table, resize(0), cells, "preserve", budget());
  expect(readStoredCell(result.cells, 2, 1)).toEqual(readStoredCell(cells, 2, 1));
  expect(result.table.columns[1].calculatedFormulaOverrides).toBeUndefined();
  expect(readStoredCell(result.cells, 3, 1)).toMatchObject({value: {content: {input: "", value: null}, format: {bold: true}}});
  expect(readStoredCell(result.cells, 4, 1)).toEqual(readStoredCell(cells, 4, 1));
});

it("rejects changed ownership and late resource failure and reuses state on unchanged geometry", () => {
  const cells = fixture();
  const same = prepareTableRowResizeCells(table, table, cells, "preserve", budget());
  expect(same.cells).toBe(cells); expect(same.table).toBe(table); expect(same.changes).toEqual([]);
  expect(() => prepareTableRowResizeCells(table, {...resize(4), id: "other"}, cells, "preserve", budget())).toThrow("ownership");
  expect(() => prepareTableRowResizeCells(table, resize(4), cells, "replace", createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 2})))).toThrow("limit");
  expect(readStoredCell(cells, 3, 0)).toMatchObject({value: {content: {input: "Total"}}});
});
