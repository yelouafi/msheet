import {expect, it, vi} from "vitest";
vi.mock("@msheet/workbook", () => {throw Error("Must not load legacy workbook");});
vi.mock("../SpreadsheetSession", () => {throw Error("Must use current session");});
import {createWorkbookSession} from "../runtime";
const id = "sheet-1", destination = "sheet-2";
const create = () => createWorkbookSession({rows: 12, cols: 8}, error => {throw error;});
async function insertionItems(session: ReturnType<typeof create>) {
  const result = await session.prepareContextMenu(destination, {kind: "cell", row: 4, col: 4});
  if (result.status !== "ready") throw Error("Expected menu");
  return result.readModel.sections.filter(section => section.id === "insertCut" || section.id === "insertCopied").flatMap(section => section.items);
}
it.each(["write", "delete"] as const)("rejects captured cut menu commands after source %s without mutations", async mutation => {
  const session = create();
  try {
    await session.pasteText("source"); await session.execute({kind: "sheet.create", name: "Report"});
    await session.selectCell(id, {row: 0, col: 0}); expect(session.cutSelection().status).toBe("cut");
    const valid = await insertionItems(session);
    expect(valid.map(item => [item.id, item.enabled])).toEqual([["insertCut.down", true], ["insertCut.right", true]]);
    await session.execute(mutation === "write" ? {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "newer source"}]} : {kind: "sheet.delete", sheetId: id});
    const stale = await insertionItems(session);
    expect(stale.every(item => !item.enabled)).toBe(true);
    const before = session.snapshot();
    for (const item of valid) {
      expect(await session.execute(item.command!)).toMatchObject({status: "rejected", code: "staleCutSource"});
      const after = session.snapshot();
      expect(after.workbook).toBe(before.workbook); expect(after.history).toEqual(before.history);
      expect(after.clipboard).toBe(before.clipboard); expect(after.selection).toEqual(before.selection);
    }
    if (mutation === "write") expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("newer source");
    expect(valid.every(item => item.enabled)).toBe(true);
  } finally {session.dispose();}
});
it.each(["write", "delete"] as const)("keeps copied insertion available after source %s and uses the owned capture", async mutation => {
  const session = create();
  try {
    await session.pasteText("source"); await session.execute({kind: "sheet.create", name: "Report"});
    await session.selectCell(id, {row: 0, col: 0}); expect(session.copySelection().status).toBe("copied");
    await session.selectCell(destination, {row: 4, col: 4});
    await session.execute(mutation === "write" ? {kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "newer source"}]} : {kind: "sheet.delete", sheetId: id});
    const items = await insertionItems(session);
    expect(items.map(item => [item.id, item.enabled])).toEqual([["insertCopied.down", true], ["insertCopied.right", true]]);
    const before = session.snapshot();
    expect((await session.execute(items[0].command!)).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.cell(destination, {row: 4, col: 4})?.input).toBe("source");
    expect(after.clipboard).toBe(before.clipboard); expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
it("imports another session's exported cut as copy data without acquiring cut authority", async () => {
  const source = create(), target = create();
  try {
    await source.pasteText("foreign source"); source.cutSelection();
    const original = source.snapshot();
    expect((await target.pasteClipboardDocuments(source.exportClipboardDocuments())).status).toBe("committed");
    expect(target.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("foreign source");
    expect(await target.execute({kind: "session.insertCutCells", shift: "down"})).toMatchObject({status: "rejected", code: "clipboardEmpty"});
    expect(source.snapshot()).toBe(original);
    expect(source.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("foreign source");
  } finally {source.dispose(); target.dispose();}
});
it("inserts a detached captured formula after deleting its source sheet with exact history", async () => {
  const session = create();
  try {
    expect((await session.execute({kind: "sheet.rename", sheetId: id, name: "Detached Origin"})).status).toBe("committed");
    expect((await session.pasteText("='Detached Origin'!B1")).status).toBe("committed");
    expect((await session.createSheet("Detached Target")).status).toBe("committed");
    session.activateSheet(id); expect(session.copySelection().status).toBe("copied");
    const clipboard = session.snapshot().clipboard;
    session.activateSheet(destination);
    expect((await session.execute({kind: "sheet.delete", sheetId: id})).status).toBe("committed");
    expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual([destination]);
    expect(session.snapshot().clipboard).toBe(clipboard); expect(session.snapshot().clipboardOverlayVisible).toBe(false);
    session.goTo("B2"); const before = session.snapshot();
    expect((await session.execute({kind: "session.insertCopiedCells", shift: "down"})).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.cell(destination, {row: 1, col: 1})?.input).toBe("='Detached Origin'!C2");
    expect(after.clipboard).toBe(clipboard); expect(after.clipboardOverlayVisible).toBe(false);
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
