import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { executeWorkbookFindCommand } from "../workbook-find-command";
const sheetId = "sheet-1";
it("replaces and advances in one publication, while retaining later observer navigation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "old"}, {row: 2, col: 2, input: "old"}]});
  const listener = vi.fn(); session.subscribe(listener);
  const result = await executeWorkbookFindCommand(session, {kind: "replaceNext", options: {query: "old", replacement: "new"}});
  expect(result).toMatchObject({ok: true, match: {address: "B2"}, nextMatch: {address: "C3"}});
  expect(listener).toHaveBeenCalledTimes(1); expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  let navigated = false;
  session.subscribe(() => {if (!navigated) {navigated = true; session.goTo("H8");}});
  const next = await executeWorkbookFindCommand(session, {kind: "replaceNext", options: {query: "old", replacement: "new"}});
  expect(next.ok).toBe(true); expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7}); session.dispose();
});
it("routes read/list selection commands and does not advance a replacement after newer navigation", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "old"}, {row: 2, col: 2, input: "old"}]});
  session.goTo("A1"); const recents = session.snapshot().recentGoToTargets;
  const all = await executeWorkbookFindCommand(session, {kind: "findAll", options: {query: "old"}});
  if (!all.ok) throw new Error("Expected matches");
  expect(await executeWorkbookFindCommand(session, {kind: "selectFindMatch", match: all.matches[0]})).toBe(true);
  expect(session.snapshot().recentGoToTargets).toBe(recents);
  const pending = executeWorkbookFindCommand(session, {kind: "replaceMatch", match: all.matches[0], options: {query: "old", replacement: "new"}});
  session.goTo("J10"); expect(await pending).toMatchObject({ok: true});
  expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 9});
  expect(await executeWorkbookFindCommand(session, {kind: "findNext", options: {query: "old"}})).toMatchObject({ok: true, match: {address: "C3"}});
  expect(await executeWorkbookFindCommand(session, {kind: "replaceAll", options: {query: "old", replacement: "new"}})).toEqual({ok: true, replacementCount: 1});
  session.dispose();
});

it("continues sheet-scoped search on the replaced match's worksheet", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "old"}, {row: 2, col: 2, input: "old"}]});
  const all = session.findAll({query: "old"}); if (!all.ok) throw new Error("Expected matches");
  await session.createSheet("Other");
  const result = await executeWorkbookFindCommand(session, {kind: "replaceMatch", match: all.matches[0], options: {query: "old", replacement: "new"}});
  expect(result).toMatchObject({ok: true, nextMatch: {sheetId, address: "C3"}});
  expect(session.snapshot().activeSheetId).toBe(sheetId); expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  session.dispose();
});

it("keeps the committed selection coherent when the follow-up range is outside the target sheet", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "old"}]});
  const all = session.findAll({query: "old"}); if (!all.ok) throw new Error("Expected matches");
  const listener = vi.fn(); session.subscribe(listener);
  const result = await executeWorkbookFindCommand(session, {kind: "replaceMatch", match: all.matches[0], options: {
    query: "old", replacement: "new", range: {start: {row: 0, col: 0}, end: {row: 100, col: 100}},
  }});
  expect(result).toMatchObject({ok: true}); expect(listener).toHaveBeenCalledTimes(1);
  expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 1})?.input).toBe("new");
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 1}); session.dispose();
});
