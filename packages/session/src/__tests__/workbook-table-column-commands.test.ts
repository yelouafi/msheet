import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookToolbarTableReadModel} from "../workbook-toolbar-table";
const sheetId = "sheet-1";
it("captures table column commands and retains workbook and selection history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  try {
    await session.pasteText("Name\tQty\nTea\t2"); await session.createTableFromReference("A1:B2", true); session.goTo("A1"); await session.clearHistory();
    const before = session.snapshot(), model = getWorkbookToolbarTableReadModel(before);
    expect(model.columnEdits.map(option => [option.id, option.command.index, option.enabled])).toEqual([["insertBefore", 0, true], ["insertAfter", 1, true], ["delete", 0, true]]);
    expect((await session.execute(model.columnEdits[0].command)).status).toBe("committed");
    expect(session.snapshot().workbook.tables["table-1"].columns.map(column => column.name)).toEqual(["Column1", "Name", "Qty"]);
    const after = session.snapshot();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().selection).toEqual(after.selection);
    expect(await session.execute(model.columnEdits[1].command)).toMatchObject({status: "rejected", code: "staleRevision"});
    session.goTo("A1"); const command = getWorkbookToolbarTableReadModel(session.snapshot()).columnEdits[0].command;
    session.beginEdit(); expect((await session.execute(command)).status).toBe("rejected");
  } finally {session.dispose();}
});
it("disables deleting the last column and rejects a descriptor made stale by a queued edit", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  try {
    await session.createTableFromReference("B2:B4", true);
    const model = getWorkbookToolbarTableReadModel(session.snapshot());
    expect(model.columnEdits[2].enabled).toBe(false);
    const edit = session.execute({kind: "cells.edit", sheetId, row: 0, col: 7, input: "outside"});
    const insert = session.execute(model.columnEdits[0].command);
    await edit; expect(await insert).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook.tables["table-1"].columns).toHaveLength(1);
  } finally {session.dispose();}
});
