import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", tableId = "table-1";
it("grows a table through Paste Special using captured values with one history entry", async () => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  try {
    await session.pasteText("Item\tDerived\n2\t\n3\t");
    await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await session.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=A2*2"});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "=2+2"}]});
    await session.selectCell(sheetId, {row: 0, col: 4}); expect(session.copySelection().status).toBe("copied");
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "99"}]});
    await session.selectCell(sheetId, {row: 3, col: 0});
    const before = session.snapshot();
    expect((await session.pasteSpecial({mode: "values", operation: "none", skipBlanks: false, transpose: false})).status).toBe("committed");
    expect(session.snapshot().workbook.tables[tableId].range.end).toEqual({row: 3, col: 1});
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 0})?.value).toEqual({kind: "number", value: 4});
    expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 8});
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
