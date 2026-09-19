import {expect, it, vi} from "vitest";
import {createWorkbookSession, loadWorkbookSession} from "../workbook-session";
import type {WorkbookResolvedRowHeights} from "@msheet/workbook-runtime";
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
const measured = (size: number): WorkbookResolvedRowHeights => ({updates: [{sheetId: "sheet-1", writes: [{index: 0, size}]}],
  automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size}]});

it("refreshes loaded geometry without creating an undo step or publishing unchanged measurements", async () => {
  const error = vi.fn(), source = createWorkbookSession({}, error);
  await source.execute(write("loaded"));
  const loaded = loadWorkbookSession(source.snapshot().workbook.document(), {}, error);
  if (loaded.status !== "loaded") throw Error(loaded.message);
  const session = loaded.session;
  session.attachRowHeightResolver(() => measured(52));
  expect((await session.refreshRowHeights().result).status).toBe("committed");
  expect(session.snapshot().workbook.sheet("sheet-1").rowHeights[0]).toBe(52);
  expect(session.snapshot().history).toEqual({undoDepth: 0, redoDepth: 0});
  const snapshot = session.snapshot().workbook;
  expect((await session.refreshRowHeights().result).status).toBe("unchanged");
  expect(session.snapshot().workbook).toBe(snapshot);
  source.dispose(); session.dispose(); expect(error).not.toHaveBeenCalled();
});

it("folds repeated refreshes into history and retains selection and both branches after undo", async () => {
  const error = vi.fn(), session = createWorkbookSession({}, error);
  const initial = session.snapshot().workbook.document();
  await session.execute(write("first")); const first = session.snapshot().workbook.document();
  session.select("sheet-1", {activeCell: {row: 3, col: 2}, ranges: [{start: {row: 3, col: 2}, end: {row: 3, col: 2}}]});
  await session.execute(write("second"));
  let height = 52; session.attachRowHeightResolver(input => input.candidate.cell("sheet-1", {row: 0, col: 0})
    ? measured(height) : {updates: [], automaticRows: []});
  const atHeight = (document: typeof initial, size: number) => ({...document, results: {...document.results, automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size}]}, sheets: {...document.sheets,
    "sheet-1": {...document.sheets["sheet-1"], rowHeights: {0: size}}}});
  await session.refreshRowHeights().result;
  height = 72; await session.refreshRowHeights().result;
  const secondMeasured = session.snapshot().workbook.document();
  expect(session.snapshot().history).toEqual({undoDepth: 2, redoDepth: 0});
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(atHeight(first, 72));
  expect(session.snapshot().selection.activeCell).toEqual({row: 3, col: 2});
  height = 60; await session.refreshRowHeights().result;
  const firstMeasured = session.snapshot().workbook.document();
  expect(session.snapshot().history).toEqual({undoDepth: 1, redoDepth: 1});
  expect((await session.redo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(atHeight(secondMeasured, 60));
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(firstMeasured);
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(initial);
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect((await session.redo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(firstMeasured);
  expect((await session.redo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(atHeight(secondMeasured, 60));
  session.dispose(); expect(error).not.toHaveBeenCalled();
});

it("keeps an active editor draft valid through measurement refresh", async () => {
  const error = vi.fn(), session = createWorkbookSession({}, error);
  await session.execute(write("original")); session.beginEdit(); session.setEditInput("draft");
  session.attachRowHeightResolver(() => measured(52));
  await session.refreshRowHeights().result;
  expect((await session.commitEdit())?.status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("draft");
  expect(session.snapshot().history.undoDepth).toBe(2);
  await session.undo(); expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("original");
  session.dispose(); expect(error).not.toHaveBeenCalled();
});
