import { expect, it } from "vitest";
import type { SpreadsheetTable } from "@msheet/core/types";
import { prepareTableCellFormats } from "../features/table-cell-formats";
import { CellEditor, readStoredCell } from "../internal/cell-store";
import { ownData } from "../internal/owned-data";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import { TABLE_HEADER_FILL, TABLE_BANDED_ROW_FILL, TABLE_TOTAL_ROW_FILL } from "@msheet/core/table-cell-style";

const table = ownData<SpreadsheetTable>({id: "t", name: "Sales", sheetId: "s", hasHeaders: true, showTotals: true,
  range: {start: {row: 2, col: 1}, end: {row: 5, col: 2}}, columns: [{id: "a", index: 0, name: "Amount"}, {id: "b", index: 1, name: "Tax"}]});
const budget = () => createCalculationBudget(resolveCalculationLimits());

it("materializes blank table cells and respects explicit colors while retaining content and annotations", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 1, {content: {kind: "literal", input: "Amount", value: "Amount"}, format: {bgColor: "#ff0000", textColor: "#000000", bold: false, italic: true}, note: {author: "A", text: "Keep"}});
  editor.set(3, 1, {content: {kind: "formula", formula: "=1+2"}, format: {displayFormat: "0.00"}});
  editor.set(4, 1, {content: {kind: "literal", input: "3", value: {kind: "number", value: 3}}, format: {bold: true}});
  const cells = editor.finish().cells;
  const result = prepareTableCellFormats(table, cells, "reject", budget());
  expect(readStoredCell(result.cells, 2, 1)).toMatchObject({value: {content: {input: "Amount"}, format: {bgColor: "#ff0000", textColor: "#000000", bold: true, italic: true}, note: {text: "Keep"}}});
  expect(readStoredCell(result.cells, 2, 2)).toMatchObject({value: {format: {bgColor: TABLE_HEADER_FILL, textColor: "#ffffff", bold: true}}});
  expect(readStoredCell(result.cells, 3, 1)).toMatchObject({value: {content: {formula: "=1+2"}, format: {displayFormat: "0.00", bgColor: TABLE_BANDED_ROW_FILL}}});
  expect(readStoredCell(result.cells, 4, 1)).toEqual(readStoredCell(cells, 4, 1));
  expect(readStoredCell(result.cells, 4, 2)).toEqual({present: false});
  expect(readStoredCell(result.cells, 5, 1)).toMatchObject({value: {format: {bgColor: TABLE_TOTAL_ROW_FILL, bold: true}}});
  expect(prepareTableCellFormats(table, result.cells, "reject", budget()).cells).toBe(result.cells);
  expect(readStoredCell(cells, 2, 1)).toMatchObject({value: {format: {bold: false}}});
});

it("requires explicit header revelation and retains headerless first-row banding", () => {
  const hidden = ownData({...table, style: {showHeaderRow: false, showFilterButtons: false, bandedRows: true, bandedColumns: false, firstColumn: false, lastColumn: false}});
  expect(() => prepareTableCellFormats(hidden, null, "reject", budget())).toThrow("reveal");
  expect(readStoredCell(prepareTableCellFormats(hidden, null, "reveal", budget()).cells, 2, 1)).toMatchObject({value: {format: {bgColor: TABLE_HEADER_FILL}}});
  expect(readStoredCell(prepareTableCellFormats({...table, hasHeaders: false}, null, "reject", budget()).cells, 2, 1)).toMatchObject({value: {format: {bgColor: TABLE_BANDED_ROW_FILL}}});
});

it("discards partial formatting on write exhaustion and reserves large scans before work", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(2, 1, {content: {kind: "literal", input: "Header", value: "Header"}});
  const cells = editor.finish().cells;
  expect(() => prepareTableCellFormats(table, cells, "reject", createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1})))).toThrow("limit");
  expect(readStoredCell(cells, 2, 1)).toEqual({present: true, value: {content: {kind: "literal", input: "Header", value: "Header"}}});
  expect(() => prepareTableCellFormats({...table, range: {start: {row: 0, col: 0}, end: {row: 1000000, col: 1000000}}}, cells, "reject", budget())).toThrow("limit");
});
