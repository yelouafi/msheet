import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookTableResizeReadModel} from "../workbook-table-resize";
async function setup() {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), sheetId = "sheet-1";
  await session.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  const model = getWorkbookTableResizeReadModel(session.snapshot())!;
  return {session, sheetId, model};
}
it("resizes both table axes as one undoable publication and preserves newly included data", async () => {
  const {session, sheetId} = await setup();
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 2, input: "preserved"}]});
  const model = getWorkbookTableResizeReadModel(session.snapshot())!, before = session.snapshot();
  expect((await session.execute({...model.command, end: {row: 4, col: 2}})).status).toBe("committed");
  expect(session.snapshot().history.undoDepth).toBe(before.history.undoDepth + 1);
  expect(session.snapshot().workbook.tables[model.tableId].range.end).toEqual({row: 4, col: 2});
  expect(session.snapshot().workbook.cell(sheetId, {row: 3, col: 2})?.value).toBe("preserved");
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  session.dispose();
});
it("rolls back both axes when the new totals destination contains authored data", async () => {
  const {session, sheetId, model} = await setup();
  await session.execute({kind: "table.setTotalsVisible", tableId: model.tableId, visible: true});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "occupied"}]});
  const fresh = getWorkbookTableResizeReadModel(session.snapshot())!, before = session.snapshot();
  expect((await session.execute({...fresh.command, end: {row: 5, col: 2}})).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  session.dispose();
});
it("rejects stale queued resizing and invalid sizes without publication", async () => {
  const {session, sheetId, model} = await setup();
  const write = session.execute({kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "change"}]});
  const resize = session.execute({...model.command, end: {row: 4, col: 2}});
  await write; const before = session.snapshot();
  expect(await resize).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot()).toBe(before);
  const fresh = getWorkbookTableResizeReadModel(before)!;
  expect(await session.execute({...fresh.command, end: {row: -1, col: 0}})).toMatchObject({status: "rejected", code: "invalidTableSize"});
  session.beginEdit("draft"); expect(getWorkbookTableResizeReadModel(session.snapshot())).toBeNull();
  session.dispose();
});

it("allows a header-only table and can restore its data rows", async () => {
  const {session, model} = await setup();
  expect(model.minimumEnd).toEqual({row: 0, col: 0});
  expect((await session.execute({...model.command, end: {row: 0, col: 0}})).status).toBe("committed");
  const fresh = getWorkbookTableResizeReadModel(session.snapshot())!;
  expect((await session.execute({...fresh.command, end: {row: 2, col: 1}})).status).toBe("committed");
  session.dispose();
});
