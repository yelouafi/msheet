import {expect, it} from "vitest";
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
