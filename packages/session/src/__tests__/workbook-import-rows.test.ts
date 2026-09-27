import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Delimited text must not load the legacy engine");});
vi.mock("../SpreadsheetSession", () => {throw Error("Delimited text must use the current session");});
import {createWorkbookSession} from "../workbook-session";

it("imports into a new active sheet with one undo restoring both document and selection", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, () => {});
  try {
    await session.pasteText("source");
    session.copySelection();
    const before = session.snapshot();
    expect((await session.importRows("Sales", [["10", "=A1*2", ""], [""], [""]])).status).toBe("committed");
    const after = session.snapshot();
    expect(after.activeSheetId).toBe("sheet-2");
    expect(after.selection.activeCell).toEqual({row: 0, col: 0});
    expect(after.workbook.cell("sheet-2", {row: 0, col: 1})?.value).toEqual({kind: "number", value: 20});
    expect(after.clipboard).toBeNull();
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(after.activeSheetId);
  } finally {session.dispose();}
});

it("resolves queued name collisions and owns row inputs at submission", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const rows = [["original"]];
    const first = session.importRows("Sales", rows);
    const second = session.importRows("sales", [["second"]]);
    rows[0][0] = "changed";
    expect((await first).status).toBe("committed");
    expect((await second).status).toBe("committed");
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.name)).toEqual(["Sheet1", "Sales", "sales 2"]);
    expect(session.snapshot().workbook.cell("sheet-2", {row: 0, col: 0})?.value).toBe("original");
    expect((await session.importRows("'  Bad/Name\n'", [])).status).toBe("committed");
    expect(session.snapshot().workbook.sheets.at(-1)?.name).toBe("Bad Name");
    const long = "x".repeat(40);
    await session.importRows(long, []); await session.importRows(long, []);
    expect(session.snapshot().workbook.sheets.at(-1)?.name).toBe("x".repeat(29) + " 2");
  } finally {session.dispose();}
});

it("keeps newer navigation and clipboard when a queued import finishes", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    await session.pasteText("source");
    const pending = session.importRows("Imported", [["new"]]);
    const cell = {row: 5, col: 2};
    session.select("sheet-1", {activeCell: cell, ranges: [{start: cell, end: cell}]});
    session.copySelection();
    const clipboard = session.snapshot().clipboard;
    expect((await pending).status).toBe("committed");
    expect(session.snapshot().activeSheetId).toBe("sheet-1");
    expect(session.snapshot().selection.activeCell).toEqual(cell);
    expect(session.snapshot().clipboard).toBe(clipboard);
  } finally {session.dispose();}
});

it("rejects imports when an edit starts before queued execution", async () => {
  const session = createWorkbookSession({}, () => {});
  try {
    const before = session.snapshot().workbook;
    const pending = session.importRows("Imported", [["new"]]);
    session.beginEdit("draft");
    expect(await pending).toMatchObject({status: "rejected", code: "editingUnavailable"});
    expect(session.snapshot().workbook).toBe(before);
    expect(session.snapshot().editing).not.toBeNull();
  } finally {session.dispose();}
});


it("imports all fields into a named sheet while leaving empty fields unmaterialized", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    expect((await session.importRows("Sales Q1", [["Product", "Qty", ""], ["Tea", "3", ""], ["Coffee", "5", "west"]])).status).toBe("committed");
    const after = session.snapshot();
    expect(after.activeSheetId).toBe("sheet-2"); expect(after.selection.activeCell).toEqual({row: 0, col: 0});
    expect(after.workbook.sheet("sheet-2").name).toBe("Sales Q1");
    expect(after.workbook.cell("sheet-2", {row: 0, col: 0})?.input).toBe("Product");
    expect(after.workbook.cell("sheet-2", {row: 1, col: 1})?.input).toBe("3");
    expect(after.workbook.cell("sheet-2", {row: 2, col: 2})?.input).toBe("west");
    expect(after.workbook.cell("sheet-2", {row: 0, col: 2})).toBeUndefined();
    expect(after.workbook.cells("sheet-2", {start: {row: 0, col: 0}, end: {row: 2, col: 2}})).toHaveLength(7);
    expect((await session.importRows("Sheet1", [["A"]])).status).toBe("committed");
    expect(session.snapshot().workbook.sheet("sheet-3").name).toBe("Sheet1 2");
  } finally {session.dispose();}
});
it("grows a two-by-two grid to import every cell of a three-by-three source", async () => {
  const session = createWorkbookSession({rows: 2, cols: 2}, () => {});
  try {
    const rows = [["A1", "B1", "C1"], ["A2", "B2", "C2"], ["A3", "B3", "C3"]], before = session.snapshot();
    expect((await session.importRows("Wide Data", rows)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.document().defaultGrid).toEqual({rows: 3, cols: 3});
    for (const [row, values] of rows.entries()) for (const [col, input] of values.entries())
      expect(after.workbook.cell("sheet-2", {row, col})?.input).toBe(input);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
