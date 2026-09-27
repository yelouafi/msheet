import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Use current workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {createWorkbookSession, getWorkbookCreateTableReadModel, prepareWorkbookTableCreation} from "../runtime";
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1";
const create = () => createWorkbookSession({formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, error => {throw error;});
it("creates the original named table from selection with exact document and selection history", async () => {
  const s = create();
  try {
    await s.pasteText("Region\tAmount\nNorth\t10\nSouth\t20"); s.goTo("A1:B3");
    const before = s.snapshot(), model = getWorkbookCreateTableReadModel(before);
    expect(model.initialRangeLabel).toBe("=$A$1:$B$3");
    const prepared = prepareWorkbookTableCreation(before, {reference: model.initialRangeLabel, hasHeaders: true});
    if (!prepared.ok) throw Error("Expected creation command");
    expect(await s.execute({...prepared.command, name: "SalesData"})).toMatchObject({status: "committed"});
    const after = s.snapshot(), range = {start: {row: 0, col: 0}, end: {row: 2, col: 1}};
    expect(after.workbook.tables["table-1"]).toMatchObject({name: "SalesData", sheetId, hasHeaders: true, range, columns: [{name: "Region", index: 0}, {name: "Amount", index: 1}]});
    expect(after.selection).toEqual({activeCell: range.start, ranges: [range]});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
    expect(s.snapshot().workbook.cell(sheetId, {row: 1, col: 0})?.input).toBe("North");
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
    expect(await s.execute({kind: "cells.edit", sheetId, row: 0, col: 3, input: "=SUM(salesdata[Amount])"})).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.cell(sheetId, {row: 0, col: 3})?.value).toEqual({kind: "number", value: 30});
  } finally {s.dispose();}
});
it("expands the original single-cell creation to its current region", async () => {
  const s = create();
  try {
    await s.pasteText("Product\tQty\nTea\t3");
    await s.execute({kind: "cells.edit", sheetId, row: 0, col: 3, input: "Separate"}); s.goTo("B2");
    const before = s.snapshot(), model = getWorkbookCreateTableReadModel(before);
    expect(model.initialRangeLabel).toBe("=$A$1:$B$2");
    expect(await s.createTableFromReference(model.initialRangeLabel, true)).toEqual({ok: true});
    const after = s.snapshot(), range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
    expect(after.workbook.tables["table-1"]).toMatchObject({name: "Table1", range, columns: [{name: "Product"}, {name: "Qty"}]});
    expect(after.selection).toEqual({activeCell: range.start, ranges: [range]});
    expect(after.workbook.cell(sheetId, {row: 0, col: 3})?.input).toBe("Separate");
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
  } finally {s.dispose();}
});
it("creates the original headerless table from a typed reference", async () => {
  const s = create();
  try {
    await s.pasteText("Product\tQty\nTea\t3"); const before = s.snapshot();
    expect(await s.createTableFromReference("=$A$1:$B$2", false)).toEqual({ok: true});
    const after = s.snapshot(), range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
    expect(after.workbook.tables["table-1"]).toMatchObject({range, hasHeaders: false, columns: [{name: "Column1", index: 0}, {name: "Column2", index: 1}]});
    expect(after.selection).toEqual({activeCell: range.start, ranges: [range]});
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
  } finally {s.dispose();}
});
it("rejects disjoint references and overlapping table creation without history", async () => {
  const s = create();
  try {
    await s.pasteText("Name\tAmount\nNorth\t10");
    await s.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 1, col: 1}, name: "SalesData"});
    const before = s.snapshot();
    expect(await s.createTableFromReference("A1,C3", true)).toMatchObject({ok: false});
    expect(await s.createTableFromReference("A2:B3", true)).toMatchObject({ok: false});
    expect(s.snapshot().workbook).toBe(before.workbook); expect(s.snapshot().selection).toEqual(before.selection); expect(s.snapshot().history).toEqual(before.history);
    await s.undo(); expect(s.snapshot().workbook.tables).toEqual({});
  } finally {s.dispose();}
});
