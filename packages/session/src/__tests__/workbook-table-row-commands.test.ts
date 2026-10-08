import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookToolbarTableReadModel} from "../workbook-toolbar-table";
it("captures body row boundaries and exact workbook and selection history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  try {
    await session.pasteText("Name\tQty\nTea\t2"); await session.createTableFromReference("A1:B2", true);
    session.goTo("A2"); await session.clearHistory();
    const before = session.snapshot(), model = getWorkbookToolbarTableReadModel(before);
    expect(model.rowEdits.map(option => [option.id, option.command.index, option.enabled])).toEqual([["insertBefore", 0, true], ["insertAfter", 1, true], ["delete", 0, true]]);
    expect((await session.execute(model.rowEdits[1].command)).status).toBe("committed");
    expect(session.snapshot().workbook.tables["table-1"].range.end.row).toBe(2);
    const after = session.snapshot();
    await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document()); expect(session.snapshot().selection).toEqual(before.selection);
    await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document()); expect(session.snapshot().selection).toEqual(after.selection);
    expect(await session.execute(model.rowEdits[0].command)).toMatchObject({status: "rejected", code: "staleRevision"});
    const current = getWorkbookToolbarTableReadModel(session.snapshot()).rowEdits[0].command;
    session.beginEdit(); expect(await session.execute(current)).toMatchObject({status: "rejected", code: "editingUnavailable"});
  } finally {session.dispose();}
});
it("disables deleting headers and totals and captures the nearest body insertion boundary", async () => {
  const session = createWorkbookSession({rows: 10, cols: 8}, () => {});
  try {
    await session.createTableFromReference("B2:C4", true); session.goTo("B2");
    let model = getWorkbookToolbarTableReadModel(session.snapshot());
    expect(model.rowEdits.map(option => [option.command.index, option.enabled])).toEqual([[0, true], [0, true], [-1, false]]);
    await session.execute({kind: "table.setTotalsVisible", tableId: "table-1", visible: true}); session.goTo("B5");
    model = getWorkbookToolbarTableReadModel(session.snapshot());
    expect(model.rowEdits.map(option => [option.command.index, option.enabled])).toEqual([[2, true], [2, true], [2, false]]);
    const edit = session.execute({kind: "cells.edit", sheetId: "sheet-1", row: 0, col: 7, input: "outside"});
    const insert = session.execute(model.rowEdits[0].command);
    await edit; expect(await insert).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook.tables["table-1"].range.end.row).toBe(4);
  } finally {session.dispose();}
});
