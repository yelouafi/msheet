import { expect, it } from "vitest";
import { copySheetCells } from "../features/sheet-copy-cells";
import { CellEditor, readStoredCell, storedCells } from "../internal/cell-store";
import type { AuthoredCell } from "../model/workbook";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

const owners = {source: {id: "s", name: "Data"}, target: {id: "copy", name: "Data (2)"},
  tables: [{from: "Sales", to: "Sales_2"}], pivotIds: {}};
const budget = () => createCalculationBudget(resolveCalculationLimits());
const literal = (value: string): AuthoredCell => ({content: {kind: "literal", value, input: value}});

it("copies sparse authored content and local hyperlinks without changing literals or external references", () => {
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, {content: {kind: "formula", formula: '=Data!A2+Sales[Amount]+Other!B2+LEN("Data!A2")'},
    note: {author: "A", text: "Keep this note"}});
  editor.set(1_000_000, 100, {...literal("Data!A2"), hyperlink: {kind: "range", sheetId: "s",
    areas: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}, {start: {row: 4, col: 0}, end: {row: 4, col: 0}}]}});
  editor.set(3, 2, {...literal("Elsewhere"), hyperlink: {kind: "range", sheetId: "other", range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}}}});
  editor.set(4, 2, {...literal("Website"), hyperlink: {kind: "external", target: "https://example.com/Data"}});
  editor.set(5, 2, {...literal("Local"), hyperlink: {kind: "range", sheetId: "s", range: {sheet: "DATA", start: {row: 0, col: 0}, end: {row: 0, col: 0}}}});
  const source = editor.finish().cells;
  const copied = copySheetCells(source, owners, createCalculationBudget(resolveCalculationLimits({maxCellReads: 5, maxMaterializedCells: 10})));
  expect([...storedCells(copied)]).toHaveLength(5);
  expect(readStoredCell(copied, 0, 0)).toMatchObject({present: true, value: {content: {formula: '=\'Data (2)\'!A2+Sales_2[Amount]+Other!B2+LEN("Data!A2")'}, note: {text: "Keep this note"}}});
  expect(readStoredCell(copied, 1_000_000, 100)).toMatchObject({present: true, value: {content: literal("Data!A2").content,
    hyperlink: {sheetId: "copy", areas: [{start: {row: 2, col: 0}, end: {row: 2, col: 0}}, {start: {row: 4, col: 0}, end: {row: 4, col: 0}}]}}});
  for (const row of [3, 4]) expect(readStoredCell(copied, row, 2)).toEqual(readStoredCell(source, row, 2));
  expect(readStoredCell(copied, 5, 2)).toMatchObject({value: {hyperlink: {sheetId: "copy", range: {sheet: "Data (2)", start: {row: 0, col: 0}, end: {row: 0, col: 0}}}}});
  expect(readStoredCell(source, 1_000_000, 100)).toMatchObject({value: {hyperlink: {sheetId: "s"}}});
  const editCopy = new CellEditor<AuthoredCell>(copied);
  editCopy.set(3, 2, literal("Changed"));
  expect(readStoredCell(editCopy.finish().cells, 3, 2)).not.toEqual(readStoredCell(source, 3, 2));
});

it("retains unchanged trees and rejects resource exhaustion without source edits", () => {
  expect(copySheetCells(null, owners, budget())).toBeNull();
  const editor = new CellEditor<AuthoredCell>(null);
  editor.set(0, 0, literal("Sales[Amount]"));
  editor.set(1, 0, literal("Data!A2"));
  const source = editor.finish().cells;
  expect(copySheetCells(source, owners, budget())).toBe(source);
  expect(() => copySheetCells(source, owners, createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("maxCellReads");
  expect([...storedCells(source)].map(([, , cell]) => cell.content)).toEqual([literal("Sales[Amount]").content, literal("Data!A2").content]);
});
