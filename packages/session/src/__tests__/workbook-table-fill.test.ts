import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
const sheetId = "sheet-1", tableId = "table-1";
it("fills a selection through table growth and restores the document in one history entry", async () => {
  const session = createWorkbookSession({rows: 20, cols: 8}, () => {});
  try {
    await session.pasteText("Item\tDerived\n2\t\n3\t");
    await session.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
    await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=A2*2"}]});
    session.select(sheetId, {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 4, col: 1}}]});
    const before = session.snapshot();
    expect((await session.fillSelection({kind: "copy", direction: "down"})).status).toBe("committed");
    expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
    expect(session.snapshot().workbook.tables[tableId].range.end.row).toBe(4);
    expect(session.snapshot().workbook.tables[tableId].columns[1].calculatedFormula).toBe("=A2*2");
    const after = session.snapshot().workbook.document();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  } finally {session.dispose();}
});
