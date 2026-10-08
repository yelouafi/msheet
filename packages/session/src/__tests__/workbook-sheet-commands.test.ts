import { expect, it } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { createWorkbookSession } from "../workbook-session";

it("creates and activates a sheet in one coherent publication with exact undo and redo", async () => {
  const session = createWorkbookSession({}, () => {});
  const events: {active: string; count: number; undo: number}[] = [];
  session.subscribe(snapshot => events.push({active: snapshot.activeSheetId, count: snapshot.workbook.sheets.length, undo: snapshot.history.undoDepth}));
  expect((await session.createSheet("Second")).status).toBe("committed");
  expect(events).toEqual([{active: "sheet-2", count: 2, undo: 1}]);
  await session.undo();
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  await session.redo();
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(events).toHaveLength(3);
  session.dispose();
});

it("does not activate an older creation after a newer selection intent", async () => {
  const session = createWorkbookSession({}, () => {});
  const pending = session.createSheet("Second");
  session.select("sheet-1", session.snapshot().selection);
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  await session.undo(); await session.redo();
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  session.dispose();
});

it("does not mistake observer-submitted or rejected creations for another command", async () => {
  const session = createWorkbookSession({}, () => {});
  let followup: ReturnType<typeof session.createSheet> | undefined;
  const active: string[] = [];
  session.subscribe(snapshot => {
    active.push(snapshot.activeSheetId);
    if (snapshot.workbook.sheets.length === 2 && !followup) followup = session.createSheet("Third");
  });
  await session.createSheet("Second"); await followup;
  expect(active).toEqual(["sheet-2", "sheet-3"]);
  const before = session.snapshot();
  expect((await session.createSheet("Third")).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  await session.execute({kind: "sheet.create", name: "Unactivated"});
  expect(session.snapshot().activeSheetId).toBe("sheet-3");
  session.dispose();
});

it("moves sheets by identity through the same queue and restores order without changing selection", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.createSheet("Second");
  const creation = session.execute({kind: "sheet.create", name: "Third", index: 0});
  const move = session.moveSheetBefore("sheet-2", "sheet-1");
  await creation; await move;
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-2", "sheet-1"]);
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  await session.undo();
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-3", "sheet-1", "sheet-2"]);
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  session.dispose();
});

it("activates a duplicate once and restores the source selection through history", async () => {
  const session = createWorkbookSession({}, () => {});
  session.select("sheet-1", createSelection({row: 4, col: 2}));
  const before = session.snapshot(), events: string[] = [];
  session.subscribe(snapshot => events.push(snapshot.activeSheetId));
  expect((await session.duplicateSheet("sheet-1", "sheet-1")).status).toBe("committed");
  expect(events).toEqual(["sheet-2"]);
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect(session.snapshot().workbook.sheets.map(sheet => sheet.id)).toEqual(["sheet-2", "sheet-1"]);
  await session.undo();
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo();
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  session.dispose();
});

it("lets newer navigation supersede copy activation and evaluates queued visibility", async () => {
  const session = createWorkbookSession({}, () => {});
  const copy = session.duplicateSheet("sheet-1", null);
  session.select("sheet-1", session.snapshot().selection);
  expect((await copy).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  await session.undo(); await session.redo();
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  const hiding = session.execute({kind: "sheet.setVisibility", sheetId: "sheet-1", visibility: "hidden"});
  const rejected = session.duplicateSheet("sheet-1", null);
  await hiding;
  const before = session.snapshot();
  expect(await rejected).toMatchObject({status: "rejected", code: "hiddenSheet"});
  expect(session.snapshot()).toBe(before);
  session.dispose();
});

it.each(["copy", "create"] as const)("finishes an existing draft on %s activation while preserving newer typed input", async kind => {
  const session = createWorkbookSession({}, () => {});
  const submit = () => kind === "copy" ? session.duplicateSheet("sheet-1", null) : session.createSheet("New sheet");
  session.beginEdit("old draft");
  expect((await submit()).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(session.snapshot().editing).toBeNull();
  await session.undo();
  session.beginEdit("next draft");
  const pending = submit();
  session.setEditInput("newer typing");
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  expect(session.snapshot().editing?.input).toBe("newer typing");
  session.dispose();
});
