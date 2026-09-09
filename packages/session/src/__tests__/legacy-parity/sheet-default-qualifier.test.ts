import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../../workbook-session";
import {getWorkbookSheetTabsReadModel} from "../../workbook-sheet-read-models";

it("reserves the workbook qualifier when allocating a default sheet name", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const sheetId = session.snapshot().activeSheetId;
  try {
    await checked(session, () => session.execute({kind: "workbook.setSettings", settings: {workbookName: "Sheet2"}}));
    await checked(session, () => session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "5"}]}));
    await checked(session, () => session.execute({kind: "name.setRange", name: "Rate", sheetId, start: {row: 0, col: 0}, scope: {kind: "workbook"}}));
    await checked(session, () => session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "=Sheet2!Rate"}]}));
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
    await checked(session, () => session.createSheet(getWorkbookSheetTabsReadModel(session.snapshot()).suggestedNewSheetName));
    expect(session.snapshot().workbook.sheet(session.snapshot().activeSheetId).name).toBe("Sheet3");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("=Sheet2!Rate");
    expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.value).toEqual({kind: "number", value: 5});
  } finally {session.dispose();}
});

async function checked(session: WorkbookSession, run: () => Promise<{readonly status: string}>) {
  const before = session.snapshot().workbook.document();
  expect((await run()).status).toBe("committed");
  const after = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw new Error("Expected session reload");
  try {
    expect(loaded.session.snapshot().workbook.document()).toEqual(after);
    expect(getWorkbookSheetTabsReadModel(loaded.session.snapshot()).suggestedNewSheetName).toBe(getWorkbookSheetTabsReadModel(session.snapshot()).suggestedNewSheetName);
    for (const sheetId of after.sheetOrder) for (const col of [0, 1]) expect(loaded.session.snapshot().workbook.cell(sheetId, {row: 0, col})).toEqual(session.snapshot().workbook.cell(sheetId, {row: 0, col}));
  } finally {loaded.session.dispose();}
}
