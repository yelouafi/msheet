import {expect, it, vi} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookRemoveDuplicatesReadModel} from "../workbook-remove-duplicates";
const sheetId = "sheet-1";
it("captures a current region and publishes compacted selection with cells and exact history", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("Name\tQty\nTea\t2\ntea\t2\nCoffee\t3"); session.goTo("A1"); await session.clearHistory();
    const model = getWorkbookRemoveDuplicatesReadModel(session.snapshot());
    expect(model).toMatchObject({enabled: true, sourceRangeLabel: "A1:B4", input: {hasHeaders: true, columnIndexes: [0, 1]}});
    const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
    const result = await session.execute(model.command!);
    expect(result.status).toBe("committed"); expect(result.duplicateRemovals?.[0]).toMatchObject({removedRowCount: 1, uniqueRowCount: 2});
    expect(listener).toHaveBeenCalledTimes(1);
    const after = session.snapshot();
    expect(after.selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 2, col: 1}}]);
    expect(after.workbook.cell(sheetId, {row: 2, col: 0})?.input).toBe("Coffee");
    expect(after.history.undoDepth).toBe(1);
    await session.undo(); expect(session.snapshot().selection).toEqual(before.selection); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
    await session.redo(); expect(session.snapshot().selection).toEqual(after.selection); expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  } finally {session.dispose();}
});
it("rejects stale dialog submissions at queue execution and retains newer navigation", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("Name\nTea\ntea"); session.goTo("A1");
    const command = getWorkbookRemoveDuplicatesReadModel(session.snapshot()).command!;
    const edit = session.execute({kind: "cells.edit", sheetId, row: 10, col: 0, input: "new"});
    const cleanup = session.execute(command);
    await edit; expect(await cleanup).toMatchObject({status: "rejected", code: "staleRevision"});
    expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 0})?.input).toBe("tea");
    const next = session.execute(getWorkbookRemoveDuplicatesReadModel(session.snapshot()).command!);
    session.goTo("F6");
    expect((await next).status).toBe("committed"); expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
  } finally {session.dispose();}
});
it("uses the active table and locks headers while allowing comparison-column drafts", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await session.pasteText("Name\tQty\nTea\t2\ntea\t3");
    await session.createTableFromReference("A1:B3", true); session.goTo("B2");
    const model = getWorkbookRemoveDuplicatesReadModel(session.snapshot(), {hasHeaders: false, columnIndexes: [0]});
    expect(model).toMatchObject({hasHeadersLocked: true, input: {hasHeaders: true, columnIndexes: [0]}, command: {operation: {kind: "table.removeDuplicates", tableId: "table-1"}}});
    expect(await session.execute(model.command!)).toMatchObject({status: "committed", duplicateRemovals: [{removedRowCount: 1, uniqueRowCount: 1}]});
    expect(session.snapshot().workbook.tables["table-1"].range.end.row).toBe(1);
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot(), {hasHeaders: true, columnIndexes: []})).toMatchObject({canApply: false, errorCode: "noColumns"});
  } finally {session.dispose();}
});
it("disables oversized selections and refuses duplicate cleanup during editing", async () => {
  const session = createWorkbookSession({rows: 1_000_000, cols: 3}, () => {});
  try {
    await session.pasteText("Name\nx\nx"); session.goTo("A1");
    const command = getWorkbookRemoveDuplicatesReadModel(session.snapshot()).command!;
    await session.selectHeader(sheetId, {kind: "all"});
    expect(getWorkbookRemoveDuplicatesReadModel(session.snapshot())).toMatchObject({enabled: false, errorCode: "sourceTooLarge"});
    session.goTo("A1"); session.beginEdit(); const before = session.snapshot();
    expect((await session.execute(command)).status).toBe("rejected"); expect(session.snapshot()).toBe(before);
  } finally {session.dispose();}
});
it("selects the captured result on an unchanged cleanup without adding history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 5}, () => {});
  try {
    await session.pasteText("Name\nTea\nCoffee"); session.goTo("A1"); await session.clearHistory();
    const result = await session.execute(getWorkbookRemoveDuplicatesReadModel(session.snapshot()).command!);
    expect(result.status).toBe("unchanged");
    expect(session.snapshot().selection.ranges).toEqual([{start: {row: 0, col: 0}, end: {row: 2, col: 0}}]);
    expect(session.snapshot().history.undoDepth).toBe(0);
  } finally {session.dispose();}
});
