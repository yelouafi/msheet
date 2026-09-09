import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", source = {row: 0, col: 0}, target = {row: 4, col: 4};
it.each([false, true])("pastes the original captured sheet after a rename with exact clipboard history (cross-sheet: %s)", async cross => {
  const session = createWorkbookSession({rows: 12, cols: 12}, () => {});
  try {
    expect((await session.execute({kind: "sheet.rename", sheetId, name: "Copy Origin"})).status).toBe("committed");
    expect((await session.execute({kind: "cells.write", sheetId, writes: [{...source, input: "='Copy Origin'!E5"}]})).status).toBe("committed");
    if (cross) expect((await session.execute({kind: "sheet.create", name: "Report"})).status).toBe("committed");
    session.selectCell(sheetId, source);
    expect(session.copySelection().status).toBe("copied");
    const clipboard = session.snapshot().clipboard;
    expect((await session.execute({kind: "sheet.rename", sheetId, name: "Renamed Origin"})).status).toBe("committed");
    const targetSheetId = cross ? "sheet-2" : sheetId;
    session.selectCell(targetSheetId, target);
    const before = session.snapshot(), document = before.workbook.document();
    expect((await session.pasteClipboard()).status).toBe("committed");
    const after = session.snapshot();
    expect(after.workbook.cell(targetSheetId, target)?.input).toBe("='Renamed Origin'!I9");
    expect(after.history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(after.clipboard).toBe(clipboard); expect(after.selection.activeCell).toEqual(target);
    expect((await session.undo())?.status).toBe("committed");
    expect(session.snapshot().workbook.document()).toEqual(document);
    expect((await session.redo())?.status).toBe("committed");
    expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
    expect(session.snapshot().clipboard).toBe(clipboard);
  } finally {session.dispose();}
});
