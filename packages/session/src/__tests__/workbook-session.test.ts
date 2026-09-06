import { expect, it } from "vitest";
import { createWorkbookSession, loadWorkbookSession, type WorkbookSessionSnapshot } from "../workbook-session";
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});

it("publishes workbook and history coherently through one owned session root", async () => {
  const session = createWorkbookSession({}, () => {}), observed: WorkbookSessionSnapshot[] = [];
  session.subscribe(snapshot => {expect(session.snapshot()).toBe(snapshot); observed.push(snapshot);});
  const first = write("10"), pending = session.execute(first);
  first.writes[0].input = "999";
  await pending;
  expect(observed).toHaveLength(1);
  expect(observed[0].workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  expect(observed[0].history).toEqual({undoDepth: 1, redoDepth: 0});
  await session.execute(write("10"));
  await session.execute({...write("20"), sheetId: "missing"});
  expect(observed).toHaveLength(1);
  await session.undo();
  expect(observed[1].workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(observed[1].history).toEqual({undoDepth: 0, redoDepth: 1});
  await session.redo();
  expect(observed[2].workbook.document()).toEqual(observed[0].workbook.document());
  expect(observed[0].history).toEqual({undoDepth: 1, redoDepth: 0});
  expect(Object.keys(session).sort()).toEqual(["activateSheet", "applyBorderPreset", "beginEdit", "cancelEdit", "clearHistory", "clearSelection", "commitEdit", "commitEditAndSelect", "commitNameBoxValue", "createSheet", "createTableFromReference", "dispose", "duplicateSheet", "execute", "formatSelection", "goTo", "goToLastCell", "moveSheetBefore", "redo", "select", "selectCellsByKind", "selectCurrentRegion", "selectVisibleCells", "setBorderStyle", "setEditInput", "snapshot", "subscribe", "undo"]);
  expect(Object.isFrozen(session)).toBe(true);
  session.dispose();
});

it("isolates observers and queues their commands after the publication they observe", async () => {
  const failure = new Error("observer"), errors: unknown[] = [], session = createWorkbookSession({}, error => errors.push(error));
  let followup: ReturnType<typeof session.execute> | undefined;
  session.subscribe(() => {throw failure;});
  session.subscribe(snapshot => {if (snapshot.workbook.revision === 1) followup = session.execute(write("20"));});
  await session.execute(write("10")); await followup;
  expect(errors).toEqual([failure, failure]);
  expect(session.snapshot().history.undoDepth).toBe(2);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("20");
  const old = session.snapshot();
  await session.clearHistory();
  expect(session.snapshot().workbook).toBe(old.workbook);
  expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  session.dispose();
});

it("validates document loading into a new isolated session and cancels undispatched work on disposal", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute(write("10"));
  const loaded = loadWorkbookSession(session.snapshot().workbook.document(), {}, () => {});
  if (loaded.status !== "loaded") throw new Error("Expected load");
  expect(loaded.session.snapshot().workbook.document()).toEqual(session.snapshot().workbook.document());
  expect(loaded.session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  await loaded.session.execute(write("20"));
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  expect(loadWorkbookSession({}, {}, () => {}).status).toBe("rejected");
  const pending = loaded.session.execute(write("30"));
  loaded.session.dispose();
  await expect(pending).rejects.toThrow("disposed");
  expect(loaded.session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("20");
  expect(() => loaded.session.subscribe(() => {})).toThrow("disposed");
  session.dispose();
});
