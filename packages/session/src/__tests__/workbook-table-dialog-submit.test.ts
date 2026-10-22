import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
it("publishes table creation and its captured selection together and restores both with history", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), listener = vi.fn();
  const before = session.snapshot(); session.subscribe(listener);
  expect(await session.createTableFromReference("C3:D5", true)).toEqual({ok: true});
  const after = session.snapshot(); expect(listener).toHaveBeenCalledTimes(1);
  expect(after.selection).toEqual({activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 4, col: 3}}]});
  expect(Object.keys(after.workbook.tables)).toHaveLength(1); expect(after.history.undoDepth).toBe(1);
  await session.undo(); expect(session.snapshot().selection).toEqual(before.selection); expect(session.snapshot().workbook.tables).toEqual({});
  await session.redo(); expect(session.snapshot().selection).toEqual(after.selection);
  session.dispose();
});
it("captures cross-sheet targets, preserves newer navigation and rejects without selection changes", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.createSheet("Other"); const other = session.snapshot().activeSheetId;
  const pending = session.createTableFromReference("Sheet1!B2:C4", true);
  session.goTo("F6"); expect(await pending).toEqual({ok: true});
  expect(session.snapshot().activeSheetId).toBe(other); expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 5});
  expect(Object.values(session.snapshot().workbook.tables)[0].sheetId).toBe(sheetId);
  const before = session.snapshot();
  expect(await session.createTableFromReference("Sheet1!B2:C4", true)).toMatchObject({ok: false}); expect(session.snapshot()).toBe(before);
  await session.execute({kind: "sheet.setVisibility", sheetId, visibility: "hidden"}); const hidden = session.snapshot();
  expect(await session.createTableFromReference("Sheet1!E2:F4", true)).toEqual({ok: false, code: "unknownSheet"}); expect(session.snapshot()).toBe(hidden);
  session.dispose();
});

it("rejects a dialog target hidden earlier in the submission queue", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("Other");
  const hide = session.execute({kind: "sheet.setVisibility", sheetId, visibility: "hidden"});
  const create = session.createTableFromReference("Sheet1!A1:B3", true);
  expect((await hide).status).toBe("committed");
  expect(await create).toEqual({ok: false, code: "unknownSheet"});
  expect(Object.keys(session.snapshot().workbook.tables)).toHaveLength(0);
  session.dispose();
});

it("keeps a dialog's table on its owner sheet: a typed reference to another sheet is rejected unchanged", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("Name\tAmount\nA\t1");
  await session.createSheet("Other");
  await session.execute({kind: "name.setRange", name: "Elsewhere", sheetId: "sheet-2", start: {row: 0, col: 0}, end: {row: 1, col: 1}});
  session.select(sheetId, {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 0, col: 0}}]});
  const before = session.snapshot();
  for (const reference of ["Other!A1:B2", "'Other'!A1:B2", "Elsewhere"])
    expect(await session.createTableFromReference(reference, true, sheetId)).toEqual({ok: false, code: "otherSheet"});
  expect(session.snapshot()).toBe(before);
  expect(await session.createTableFromReference("Sheet1!A1:B2", true, sheetId)).toEqual({ok: true});
  expect(Object.values(session.snapshot().workbook.tables).map(table => table.sheetId)).toEqual([sheetId]);
  session.dispose();
});
