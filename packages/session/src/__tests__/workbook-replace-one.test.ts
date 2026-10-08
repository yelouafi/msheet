import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1", target = {sheetId, row: 2, col: 2};
it("replaces one occurrence and publishes the write, selected result and cancelled draft together", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "old old"}]});
  session.beginEdit("draft"); const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(await session.replaceNext({query: "old", replacement: "new"})).toMatchObject({ok: true, replacementCount: 1, match: {row: 2, col: 2, input: "old old"}});
  const after = session.snapshot();
  expect(after.workbook.cell(sheetId, target)?.input).toBe("new old");
  expect(after.selection.activeCell).toEqual({row: 2, col: 2}); expect(after.editing).toBeNull();
  expect(listener).toHaveBeenCalledTimes(1); expect(after.recentGoToTargets).toBe(before.recentGoToTargets);
  await session.undo(); expect(session.snapshot().selection).toEqual(before.selection); expect(session.snapshot().workbook.cell(sheetId, target)?.input).toBe("old old");
  await session.redo(); expect(session.snapshot().selection).toEqual(after.selection);
  session.dispose();
});
it("revalidates saved matches at execution and preserves later navigation or draft changes", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "old"}]});
  const update = session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "unrelated"}]});
  const stale = session.replaceMatch(target, {query: "old", replacement: "new"}); await update;
  expect(await stale).toEqual({ok: false, code: "noMatch"}); expect(session.snapshot().workbook.cell(sheetId, target)?.input).toBe("unrelated");
  const pending = session.replaceMatch(target, {query: "unrelated", replacement: "old"}); session.goTo("H8");
  expect(await pending).toMatchObject({ok: true}); expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7});
  session.beginEdit("first"); const editing = session.replaceMatch(target, {query: "old", replacement: "new"}); session.setEditInput("second");
  expect(await editing).toMatchObject({ok: true}); expect(session.snapshot().editing?.input).toBe("second");
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 7}); session.dispose();
});
it("selects a no-op match without history and rejects hidden or out-of-bounds saved targets", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "same"}]});
  const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(await session.replaceMatch(target, {query: "same", replacement: "same"})).toMatchObject({ok: true, replacementCount: 0});
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(listener).toHaveBeenCalledTimes(1); expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2});
  await session.createSheet("Other"); await session.execute({kind: "sheet.setVisibility", sheetId, visibility: "hidden"});
  session.beginEdit("keep"); const hidden = session.snapshot();
  expect(await session.replaceMatch(target, {query: "same", replacement: "new"})).toEqual({ok: false, code: "noMatch"});
  expect(await session.replaceMatch({...target, sheetId: hidden.activeSheetId, row: 100}, {query: "same", replacement: "new"})).toEqual({ok: false, code: "noMatch"});
  expect(session.snapshot()).toBe(hidden); session.dispose();
});
it("uses captured search order for queued replace-next and wraps visible worksheet results", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 4, input: "old"}, {row: 4, col: 1, input: "old"}]});
  const first = session.replaceNext({query: "old", replacement: "new", searchBy: "columns"});
  session.goTo("J10"); expect(await first).toMatchObject({ok: true, match: {row: 4, col: 1}});
  expect(session.snapshot().selection.activeCell).toEqual({row: 9, col: 9});
  expect(await session.replaceNext({query: "old", replacement: "new"})).toMatchObject({ok: true, match: {row: 1, col: 4}});
  expect(await session.replaceNext({query: "old", replacement: "new"})).toEqual({ok: false, code: "noMatch"}); session.dispose();
});

it("selects replacements whose localized text changes but canonical formula stays unchanged", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await session.execute({kind: "workbook.setSettings", settings: {functionLanguage: "fr"}});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 2, input: "=SOMME(1)"}]});
  session.beginEdit("draft"); const before = session.snapshot(), listener = vi.fn(); session.subscribe(listener);
  expect(await session.replaceMatch(target, {query: "SOMME", replacement: "SUM"})).toMatchObject({ok: true, replacementCount: 1});
  expect(session.snapshot().workbook).toBe(before.workbook); expect(session.snapshot().history).toBe(before.history);
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 2}); expect(session.snapshot().editing).toBeNull();
  expect(listener).toHaveBeenCalledTimes(1); session.dispose();
});
