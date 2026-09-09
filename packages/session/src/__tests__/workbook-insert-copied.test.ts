import {expect, it} from "vitest";
import {createWorkbookSession, type WorkbookSessionCommand} from "../workbook-session";
const id = "sheet-1", target = {row: 4, col: 4};
it.each(["down", "right"] as const)("inserts copied cells %s through menu commands with one undo step and a reusable clipboard", async shift => {
  const session = createWorkbookSession({rows: 20, cols: 20}, () => {});
  try {
    await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "=E5"}, {...target, input: "7"}]});
    session.selectCell(id, {row: 0, col: 0}); session.copySelection();
    const clipboard = session.snapshot().clipboard;
    const menu = await session.prepareContextMenu(id, {kind: "cell", ...target});
    if (menu.status !== "ready") throw Error("Expected menu");
    const item = menu.readModel.sections.find(section => section.id === "insertCopied")!.items.find(item => item.id === `insertCopied.${shift}`)!;
    expect(item.enabled).toBe(true);
    const before = session.snapshot();
    expect((await session.execute(item.command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.clipboard).toBe(clipboard);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.workbook.cell(id, target)?.input).toBe(shift === "down" ? "=I10" : "=J9");
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
it("rejects cut, disjoint, editing and malformed requests without losing the clipboard", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  try {
    session.cutSelection();
    expect(await session.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "rejected", code: "invalidInsertCopied"});
    session.select(id, {activeCell: {row: 0, col: 0}, ranges: [0, 2].map(row => ({start: {row, col: 0}, end: {row, col: 0}}))}); session.copySelection();
    const before = session.snapshot();
    expect(await session.execute({kind: "session.insertCopiedCells", shift: "right"})).toMatchObject({status: "rejected", code: "invalidInsertClipboard"});
    expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().clipboard).toBe(before.clipboard);
    expect(await session.execute({kind: "session.insertCopiedCells"} as WorkbookSessionCommand)).toMatchObject({status: "rejected", code: "invalidInsertCopied"});
    session.beginEdit();
    expect(await session.execute({kind: "session.insertCopiedCells", shift: "down"})).toMatchObject({status: "rejected", code: "editingUnavailable"});
  } finally {session.dispose();}
});
