import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";

it("navigates qualified and named references without mutating workbook history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("Other Data"); const other = session.snapshot().activeSheetId;
  await session.execute({kind: "name.setRange", name: "Target", sheetId, start: {row: 2, col: 2}, end: {row: 3, col: 3}});
  const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(session.goTo("Target")).toMatchObject({ok: true, sheetId});
  expect(session.snapshot().selection).toEqual({activeCell: {row: 2, col: 2}, ranges: [{start: {row: 2, col: 2}, end: {row: 3, col: 3}}]});
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(listener).toHaveBeenCalledTimes(1);
  expect(session.goTo("'Other Data'!B2")).toMatchObject({ok: true, sheetId: other});
  session.activateSheet(sheetId); expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  session.activateSheet(other); expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1});
  const current = session.snapshot();
  expect(session.goTo("A100")).toEqual({ok: false, code: "invalidReference"}); expect(session.snapshot()).toBe(current);
  session.dispose(); expect(() => session.goTo("A1")).toThrow("disposed");
});

it("expands merge selections and cancels editing only after successful resolution", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  session.beginEdit("uncommitted"); const editing = session.snapshot();
  expect(session.goTo("Missing!B2")).toMatchObject({ok: false}); expect(session.snapshot()).toBe(editing);
  const listener = vi.fn(); session.subscribe(listener);
  expect(session.goTo("B2")).toEqual({ok: true, sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}});
  expect(session.snapshot().editing).toBeNull(); expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect(session.snapshot().workbook).toBe(editing.workbook); expect(listener).toHaveBeenCalledTimes(1);
  session.beginEdit("another draft"); listener.mockClear();
  session.goTo("A1:B2"); expect(session.snapshot().editing).toBeNull(); expect(listener).toHaveBeenCalledTimes(1);
  await session.createSheet("Hidden"); const hidden = session.snapshot().activeSheetId;
  await session.execute({kind: "sheet.setVisibility", sheetId: hidden, visibility: "hidden"});
  const beforeHidden = session.snapshot();
  expect(session.goTo("Hidden!A1")).toEqual({ok: false, code: "unknownSheet"}); expect(session.snapshot()).toBe(beforeHidden);
  session.dispose();
});
