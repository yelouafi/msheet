import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", tableId = "table-1";
it.each([false, true])("settles cut clipboard, source cells and destination table atomically (reject=%s)", async reject => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  try {
    await session.pasteText("Item\tDerived\n2\t\n3\t");
    await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 3, input: "4"}, {row: 0, col: 4, input: "=D1*2"}]});
    if (reject) await session.execute({kind: "dataValidation.create", sheetId, definition: {
      ranges: [{start: {row: 0, col: 4}, end: {row: 0, col: 4}}], condition: {kind: "boolean"}, allowBlank: true, invalidBehavior: "reject",
    }});
    session.select(sheetId, {activeCell: {row: 0, col: 3}, ranges: [{start: {row: 0, col: 3}, end: {row: 0, col: 4}}]});
    expect(session.cutSelection().status).toBe("cut");
    await session.selectCell(sheetId, {row: 3, col: 0});
    const before = session.snapshot();
    const result = await session.pasteClipboard();
    if (reject) {
      expect(result).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(session.snapshot().workbook).toBe(before.workbook);
      expect(session.snapshot().clipboard).toBe(before.clipboard);
      expect(session.snapshot().history).toEqual(before.history);
    } else {
      expect(result.status).toBe("committed");
      expect(session.snapshot().clipboard).toBeNull();
      expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(3);
      expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.value).toEqual({kind: "number", value: 4});
      expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 3})?.input ?? "").toBe("");
      const after = session.snapshot().workbook.document();
      await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
      await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
    }
  } finally {session.dispose();}
});
