import { expect, it } from "vitest";
import type {AuthoredTable as SpreadsheetTable} from "../model/workbook";
import { validateTableResizePlacement } from "../features/table-resize-placement";
import { prepareTableRowResize } from "../features/table-row-resize";
import { createEmptyWorkbook } from "../model/create-workbook";
import { CellEditor } from "../internal/cell-store";
import type { AuthoredCell, CalculatedCell } from "../model/workbook";
import { ownData } from "../internal/owned-data";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const budget = () => createCalculationBudget(resolveCalculationLimits());
const sheet = createEmptyWorkbook().document.sheets["sheet-1"];
const table = ownData<SpreadsheetTable>({id: "t", name: "T", sheetId: sheet.id, hasHeaders: true, showTotals: true,
  range: {start: {row: 0, col: 0}, end: {row: 3, col: 1}}, columns: [{id: "a", name: "A", index: 0}, {id: "b", name: "B", index: 1}]});
const next = prepareTableRowResize(table, 4, {rows: sheet.gridRows, cols: sheet.gridCols}, budget()).table;
const input = {sheet, tables: [table], calculated: null};

it("admits ordinary body data but requires an explicit decision for occupied totals destinations", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(4, 0, {content: {kind: "literal", input: "existing body data", value: "existing body data"}});
  const body = editor.finish().cells;
  expect(() => validateTableResizePlacement(table, next, "reject", {...input, sheet: {...sheet, cells: body}}, budget())).not.toThrow();
  const occupied = new CellEditor<AuthoredCell>(body);
  occupied.set(5, 1, {content: {kind: "formula", formula: '=""'}});
  const cells = occupied.finish().cells;
  expect(() => validateTableResizePlacement(table, next, "reject", {...input, sheet: {...sheet, cells}}, budget())).toThrow("authored content");
  expect(() => validateTableResizePlacement(table, next, "replace", {...input, sheet: {...sheet, cells}}, budget())).not.toThrow();
  expect(table.range.end.row).toBe(3);
});

it("rejects other tables, partial merge intersections and blank generated footprints regardless of content policy", () => {
  const range = {start: {row: 5, col: 1}, end: {row: 6, col: 2}};
  const other = {...table, id: "other", range};
  for (const policy of ["reject", "replace"] as const) {
    expect(() => validateTableResizePlacement(table, next, policy, {...input, tables: [table, other]}, budget())).toThrow("another table");
    expect(() => validateTableResizePlacement(table, next, policy, {...input, sheet: {...sheet, merges: {m: range}}}, budget())).toThrow("merged or generated");
    expect(() => validateTableResizePlacement(table, next, policy, {...input, generated: {cells: null, regions: [{sheetId: sheet.id, anchor: range.start, range, width: 2, height: 2}]}}, budget())).toThrow("merged or generated");
  }
});

it("protects a spill child even when its anchor remains outside the new table", () => {
  const editor = new CellEditor<CalculatedCell>(null);
  editor.set(4, 1, {value: null, spill: {kind: "child", anchor: {row: 4, col: 3}}});
  expect(() => validateTableResizePlacement(table, next, "replace", {...input, calculated: editor.finish().cells}, budget())).toThrow("spilled");
});

it("permits retained total content and rejects foreign ownership, grid overflow or work exhaustion", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(3, 0, {content: {kind: "literal", input: "Total", value: "Total"}});
  expect(() => validateTableResizePlacement(table, table, "reject", {...input, sheet: {...sheet, cells: editor.finish().cells}}, budget())).not.toThrow();
  expect(() => validateTableResizePlacement(table, {...next, id: "other"}, "reject", input, budget())).toThrow("ownership");
  expect(() => validateTableResizePlacement(table, next, "reject", {...input, sheet: {...sheet, gridRows: 5}}, budget())).toThrow("inside");
  expect(() => validateTableResizePlacement(table, next, "reject", {...input, tables: [table, {...table, id: "remote", sheetId: "remote"}]},
    createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("limit");
});
