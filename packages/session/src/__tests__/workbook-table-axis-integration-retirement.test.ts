import {expect, it, vi} from "vitest";
vi.mock("../SpreadsheetSession", () => {throw Error("Use current session");});
import {FULL_PRESET_FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookSession, getWorkbookToolbarTableReadModel} from "../runtime";

async function setup(text: string, cols: number, totalColumn?: number) {
  const s = createWorkbookSession({formulaFunctionPacks: FULL_PRESET_FORMULA_FUNCTION_PACKS}, error => {throw error;});
  await s.pasteText(text);
  await s.execute({kind: "table.create", sheetId: "sheet-1", start: {row: 0, col: 0}, end: {row: 2, col: cols - 1}, name: "SalesData"});
  if (totalColumn !== undefined) {
    await s.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true});
    await s.execute({kind: "table.setColumnTotal", tableId: "table-1", columnId: s.snapshot().workbook.tables["table-1"].columns[totalColumn].id, total: {kind: "aggregate", function: "sum"}});
  }
  return s;
}

it.each(["rows", "columns"] as const)("edits original table %s with totals, selection and exact history", async axis => {
  const rows = axis === "rows";
  const s = await setup(rows ? "Status\tAmount\nOpen\t10\nClosed\t20" : "Product\tQty\tPrice\nTea\t2\t5\nCoffee\t3\t7", rows ? 2 : 3, rows ? 1 : 2);
  try {
    s.goTo(rows ? "A2" : "B1:B4");
    const before = s.snapshot(), model = getWorkbookToolbarTableReadModel(before);
    const insert = rows ? model.rowEdits[1] : model.columnEdits[0];
    expect(insert.enabled).toBe(true);
    expect(await s.execute(insert.command)).toMatchObject({status: "committed"});
    const inserted = s.snapshot();
    expect(inserted.workbook.tables["table-1"].range).toEqual({start: {row: 0, col: 0}, end: {row: rows ? 4 : 3, col: rows ? 1 : 3}});
    expect(inserted.selection.ranges).toEqual([rows ? {start: {row: 2, col: 0}, end: {row: 2, col: 1}} : {start: {row: 0, col: 1}, end: {row: 3, col: 1}}]);
    if (rows) expect(inserted.workbook.cell("sheet-1", {row: 2, col: 0})).toBeUndefined();
    else {
      expect(inserted.workbook.tables["table-1"].columns.map(column => column.name)).toEqual(["Product", "Column2", "Qty", "Price"]);
      expect(inserted.workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("Column2");
    }
    expect(inserted.workbook.cell("sheet-1", {row: rows ? 4 : 3, col: rows ? 1 : 3}))
      .toMatchObject({input: `=SUBTOTAL(109,SalesData[${rows ? "Amount" : "Price"}])`, value: {kind: "number", value: rows ? 30 : 12}});
    const updated = getWorkbookToolbarTableReadModel(inserted);
    expect(await s.execute((rows ? updated.rowEdits : updated.columnEdits)[2].command)).toMatchObject({status: "committed"});
    const deleted = s.snapshot();
    expect(deleted.workbook.tables["table-1"].range).toEqual(before.workbook.tables["table-1"].range);
    expect(deleted.workbook.tables["table-1"].columns.map(column => column.name)).toEqual(before.workbook.tables["table-1"].columns.map(column => column.name));
    expect(deleted.workbook.cell("sheet-1", {row: 3, col: rows ? 1 : 2})?.input).toBe(`=SUBTOTAL(109,SalesData[${rows ? "Amount" : "Price"}])`);
    expect(deleted.history.undoDepth).toBe(before.history.undoDepth + 2);
    for (const state of [inserted, before]) {
      await s.undo(); expect(s.snapshot().workbook.document()).toEqual(state.workbook.document()); expect(s.snapshot().selection).toEqual(state.selection);
    }
    for (const state of [inserted, deleted]) {
      await s.redo(); expect(s.snapshot().workbook.document()).toEqual(state.workbook.document()); expect(s.snapshot().selection).toEqual(state.selection);
    }
  } finally {s.dispose();}
});

it("uses visible table bounds for original hidden-header column edits", async () => {
  const s = await setup("Product\tQty\nTea\t2\nCoffee\t3", 2);
  try {
    await s.execute({kind: "table.setStyle", tableId: "table-1", options: {showHeaderRow: false}});
    s.goTo("B1"); expect(getWorkbookToolbarTableReadModel(s.snapshot()).columnEdits).toEqual([]);
    s.goTo("B2"); const before = s.snapshot(), insert = getWorkbookToolbarTableReadModel(before).columnEdits[0];
    expect(insert.enabled).toBe(true);
    expect(await s.execute(insert.command)).toMatchObject({status: "committed"});
    const after = s.snapshot();
    expect(after.workbook.tables["table-1"].columns.map(column => column.name)).toEqual(["Product", "Column2", "Qty"]);
    expect(after.selection.ranges).toEqual([{start: {row: 1, col: 1}, end: {row: 2, col: 1}}]);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
    await s.redo(); expect(s.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(s.snapshot().selection).toEqual(after.selection);
  } finally {s.dispose();}
});

it("captures the selected table row and column bands rather than only the active cell", async () => {
  const s = await setup("Product\tQty\tPrice\nTea\t2\t5\nCoffee\t3\t7", 3, 2);
  try {
    s.goTo("B1:C4");
    const columns = getWorkbookToolbarTableReadModel(s.snapshot()).columnEdits;
    expect(columns.map(option => [option.command.index, option.command.count])).toEqual([[1, 2], [3, 2], [1, 2]]);
    s.goTo("A2:C3");
    const rows = getWorkbookToolbarTableReadModel(s.snapshot()).rowEdits;
    expect(rows.map(option => [option.command.index, option.command.count])).toEqual([[0, 2], [2, 2], [0, 2]]);
    const before = s.snapshot();
    expect(await s.execute(rows[1].command)).toMatchObject({status: "committed"});
    expect(s.snapshot().selection.ranges).toEqual([{start: {row: 3, col: 0}, end: {row: 4, col: 2}}]);
    expect(s.snapshot().workbook.tables["table-1"].range.end.row).toBe(5);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
  } finally {s.dispose();}
});

it("applies multi-column edits and disables ambiguous or whole-table column deletion", async () => {
  const s = await setup("Product\tQty\tPrice\nTea\t2\t5\nCoffee\t3\t7", 3, 2);
  try {
    s.goTo("B1:D4"); // Clip the selection at the table's right edge.
    const before = s.snapshot(), model = getWorkbookToolbarTableReadModel(before);
    expect(model.columnEdits[0].command.count).toBe(2);
    expect(await s.execute(model.columnEdits[0].command)).toMatchObject({status: "committed"});
    const inserted = s.snapshot();
    expect(inserted.workbook.tables["table-1"].columns).toHaveLength(5);
    expect(inserted.selection.ranges).toEqual([{start: {row: 0, col: 1}, end: {row: 3, col: 2}}]);
    expect(await s.execute(getWorkbookToolbarTableReadModel(inserted).columnEdits[2].command)).toMatchObject({status: "committed"});
    expect(s.snapshot().workbook.tables["table-1"].columns.map(column => column.name)).toEqual(["Product", "Qty", "Price"]);
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(inserted.workbook.document());
    await s.undo(); expect(s.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(s.snapshot().selection).toEqual(before.selection);
    s.goTo("A1:C4"); expect(getWorkbookToolbarTableReadModel(s.snapshot()).columnEdits[2].enabled).toBe(false);
    const snapshot = s.snapshot();
    const multiple = getWorkbookToolbarTableReadModel({...snapshot, selection: {...snapshot.selection, ranges: [
      {start: {row: 1, col: 0}, end: {row: 1, col: 0}},
      {start: {row: 2, col: 1}, end: {row: 2, col: 1}},
    ]}});
    expect([...multiple.columnEdits, ...multiple.rowEdits]).toHaveLength(6);
    expect([...multiple.columnEdits, ...multiple.rowEdits].every(option => !option.enabled)).toBe(true);
  } finally {s.dispose();}
});
