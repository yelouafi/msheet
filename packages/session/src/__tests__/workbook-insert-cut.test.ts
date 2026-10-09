import {expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSessionCommand} from "../workbook-session";
const id = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
async function fixture() {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "3"}, {row: 0, col: 1, input: "=A1*2"},
    {row: 4, col: 4, input: "lane"}, {row: 8, col: 8, input: "=A1"}]});
  session.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1)]});
  return session;
}
it.each(["down", "right"] as const)("inserts cut cells %s with one history entry, target selection, and cleared cut overlay", async shift => {
  const session = await fixture();
  try {
    expect(session.cutSelection().status).toBe("cut");
    session.selectCell(id, {row: 4, col: 4});
    const before = session.snapshot();
    expect((await session.execute({kind: "session.insertCutCells", shift})).status).toBe("committed");
    const after = session.snapshot();
    expect(after.clipboard).toBeNull();
    expect(after.selection).toEqual({activeCell: {row: 4, col: 4}, ranges: [range(4, 4, 4, 5)]});
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.workbook.cell(id, {row: 0, col: 0})).toBeUndefined();
    expect(after.workbook.cell(id, {row: 4, col: 5})?.input).toBe("=E5*2");
    expect(after.workbook.cell(id, shift === "down" ? {row: 5, col: 4} : {row: 4, col: 6})?.input).toBe("lane");
    expect(after.workbook.cell(id, {row: 8, col: 8})?.input).toBe("=E5");
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
it("offers cut insertion descriptors in the menu and disables an overlapping insertion lane", async () => {
  const session = await fixture();
  try {
    session.cutSelection();
    const menu = await session.prepareContextMenu(id, {kind: "cell", row: 4, col: 4});
    if (menu.status !== "ready") throw Error("Expected menu");
    const items = menu.readModel.sections.find(section => section.id === "insertCut")!.items;
    expect(items.map(item => [item.id, item.enabled])).toEqual([["insertCut.down", true], ["insertCut.right", true]]);
    expect((await session.execute(items[0].command!)).status).toBe("committed");
    session.select(id, {activeCell: {row: 4, col: 4}, ranges: [range(4, 4, 4, 5)]}); session.cutSelection();
    const overlap = await session.prepareContextMenu(id, {kind: "cell", row: 2, col: 4});
    if (overlap.status !== "ready") throw Error("Expected menu");
    expect(overlap.readModel.sections.find(section => section.id === "insertCut")!.items.map(item => item.enabled)).toEqual([false, true]);
    const before = session.snapshot();
    expect(await session.execute({kind: "session.insertCutCells", shift: "down"})).toMatchObject({status: "rejected", code: "sourceIntersectsInsertLane"});
    expect(session.snapshot().workbook).toBe(before.workbook);
    expect(session.snapshot().clipboard).toBe(before.clipboard);
    expect(session.snapshot().selection).toEqual(before.selection);
  } finally {session.dispose();}
});
it("rejects copied, stale, editing, and malformed insertion requests without consuming the clipboard", async () => {
  const session = await fixture();
  try {
    session.copySelection(); session.selectCell(id, {row: 4, col: 4});
    expect(await session.execute({kind: "session.insertCutCells", shift: "down"})).toMatchObject({status: "rejected", code: "invalidInsertCut"});
    session.selectCell(id, {row: 0, col: 0}); session.cutSelection();
    const cut = session.snapshot().clipboard;
    session.selectCell(id, {row: 4, col: 4});
    expect(await session.execute({kind: "session.insertCutCells"} as WorkbookSessionCommand)).toMatchObject({status: "rejected", code: "invalidInsertCut"});
    session.beginEdit();
    expect(await session.execute({kind: "session.insertCutCells", shift: "right"})).toMatchObject({status: "rejected", code: "editingUnavailable"});
    session.cancelEdit();
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 9, col: 9, input: "changed"}]});
    expect(await session.execute({kind: "session.insertCutCells", shift: "down"})).toMatchObject({status: "rejected", code: "staleCutSource"});
    expect(session.snapshot().clipboard).toBe(cut);
    const menu = await session.prepareContextMenu(id, {kind: "cell", row: 4, col: 4});
    if (menu.status !== "ready") throw Error("Expected menu");
    expect(menu.readModel.sections.find(section => section.id === "insertCut")!.items).toHaveLength(2);
    expect(menu.readModel.sections.find(section => section.id === "insertCut")!.items.every(item => !item.enabled)).toBe(true);
  } finally {session.dispose();}
});
it("keeps captured source and target while newer navigation and a new cut survive queued completion", async () => {
  const session = await fixture();
  try {
    session.cutSelection(); session.selectCell(id, {row: 4, col: 4});
    const pending = session.execute({kind: "session.insertCutCells", shift: "right"});
    session.selectCell(id, {row: 8, col: 8}); session.cutSelection();
    const newerCut = session.snapshot().clipboard;
    expect((await pending).status).toBe("committed");
    expect(session.snapshot().selection.activeCell).toEqual({row: 8, col: 8});
    expect(session.snapshot().clipboard).toBe(newerCut);
    expect(session.snapshot().workbook.cell(id, {row: 4, col: 5})?.input).toBe("=E5*2");
  } finally {session.dispose();}
});
it("inserts across sheets and restores the destination selection through undo and redo", async () => {
  const session = await fixture();
  try {
    await session.execute({kind: "sheet.create", name: "Report"});
    await session.execute({kind: "cells.write", sheetId: "sheet-2", writes: [{row: 2, col: 2, input: "target lane"}]});
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [range(0, 0, 0, 1)]}); session.cutSelection();
    session.selectCell("sheet-2", {row: 2, col: 2});
    const before = session.snapshot();
    expect((await session.execute({kind: "session.insertCutCells", shift: "down"})).status).toBe("committed");
    const after = session.snapshot();
    expect(after.activeSheetId).toBe("sheet-2");
    expect(after.selection.ranges).toEqual([range(2, 2, 2, 3)]);
    expect(after.workbook.cell("sheet-2", {row: 2, col: 3})?.input).toBe("=C3*2");
    expect(after.workbook.cell("sheet-2", {row: 3, col: 2})?.input).toBe("target lane");
    expect(after.workbook.cell(id, {row: 8, col: 8})?.input).toBe("=Report!C3");
    await session.undo();
    expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
    expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo();
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().selection).toEqual(after.selection);
  } finally {session.dispose();}
});
