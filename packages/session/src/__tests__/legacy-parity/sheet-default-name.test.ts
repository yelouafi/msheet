import {expect, it} from "vitest";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession} from "../../workbook-session";
import {getWorkbookSheetTabsReadModel} from "../../workbook-sheet-read-models";

it("allocates a unique default sheet name after deletion", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const sheet1Id = session.snapshot().activeSheetId;
  const add = async () => {
    const name = getWorkbookSheetTabsReadModel(session.snapshot()).suggestedNewSheetName;
    await checked(session, () => session.createSheet(name));
    return session.snapshot().activeSheetId;
  };
  const write = (sheetId: string, input: string) => checked(session, () => session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input}]}));
  try {
    const sheet2Id = await add(), sheet3Id = await add();
    await write(sheet3Id, "4");
    await write(sheet1Id, "=Sheet3!A1");
    await checked(session, () => session.execute({kind: "sheet.delete", sheetId: sheet2Id}));
    const addedSheetId = await add();
    expect(session.snapshot().workbook.sheet(addedSheetId).name).toBe("Sheet4");
    await write(addedSheetId, "30");
    expect(session.snapshot().workbook.cell(sheet1Id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 4});
    await checked(session, () => session.moveSheetBefore(addedSheetId, sheet3Id));
    expect(session.snapshot().workbook.document().sheetOrder).toEqual([sheet1Id, addedSheetId, sheet3Id]);
    expect(session.snapshot().workbook.cell(sheet1Id, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 4});
  } finally {session.dispose();}
});

it("reserves workbook qualifier names when suggesting a new sheet", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  try {
    await checked(session, () => session.execute({kind: "workbook.setSettings", settings: {workbookName: "sHeEt2"}}));
    expect(getWorkbookSheetTabsReadModel(session.snapshot()).suggestedNewSheetName).toBe("Sheet3");
    await checked(session, () => session.createSheet(getWorkbookSheetTabsReadModel(session.snapshot()).suggestedNewSheetName));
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
    for (const sheetId of after.sheetOrder) expect(loaded.session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toEqual(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0}));
  } finally {loaded.session.dispose();}
}
