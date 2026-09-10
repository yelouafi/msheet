import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
it("reports committed sheet commands with captured names, but not failed/unchanged commands or history replay", async () => {
  const session = createWorkbookSession({}, () => {});
  expect(session.snapshot().sheetCommandFeedback).toBeNull();
  await session.createSheet("Other");
  expect(session.snapshot().sheetCommandFeedback).toEqual({id: 1, kind: "added", name: "Other"});
  await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Data"});
  expect(session.snapshot().sheetCommandFeedback).toEqual({id: 2, kind: "renamed", name: "Data"});
  const renamed = session.snapshot().sheetCommandFeedback;
  await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Other"});
  await session.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Data"});
  expect(session.snapshot().sheetCommandFeedback).toBe(renamed);
  await session.undo(); await session.redo();
  expect(session.snapshot().sheetCommandFeedback).toBe(renamed);
  for (const [command, kind, name] of [
    [{kind: "sheet.moveBefore", sheetId: "sheet-1", beforeSheetId: null}, "moved", "Data"],
    [{kind: "sheet.setTabColor", sheetId: "sheet-1", color: "#ffffff"}, "color-set", "Data"],
    [{kind: "sheet.setTabColor", sheetId: "sheet-1", color: null}, "color-cleared", "Data"],
    [{kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden"}, "hidden", "Data"],
    [{kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "visible"}, "unhidden", "Data"],
    [{kind: "session.duplicateSheet", sheetId: "sheet-1", beforeSheetId: null}, "copied", "Data"],
    [{kind: "sheet.delete", sheetId: "sheet-1"}, "deleted", "Data"],
  ] as const) {
    const id = session.snapshot().sheetCommandFeedback!.id;
    expect((await session.execute(command)).status).toBe("committed");
    expect(session.snapshot().sheetCommandFeedback).toEqual({id: id + 1, kind, name});
  }
  session.dispose();
});
