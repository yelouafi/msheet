import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS } from "@msheet/core/protection";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { expect, it, vi } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const sheetId = "sheet-1";
it("rechecks queued input and captures replacement options and sheet scope at submission", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const write = session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "old old"}]});
  const options = {query: "old", replacement: "new"};
  const pending = session.replaceAll(options); options.replacement = "wrong";
  session.goTo("E5"); await write;
  expect(await pending).toEqual({ok: true, replacementCount: 2});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("new new");
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 4});
  await session.undo(); expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("old old");
  await session.redo(); expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})?.input).toBe("new new");
  session.dispose();
});
it("commits workbook-wide replacements once and rejects all writes when any sheet is protected", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.createSheet("Other"); const other = session.snapshot().activeSheetId;
  for (const id of [sheetId, other]) await session.execute({kind: "cells.write", sheetId: id, writes: [{row: 0, col: 0, input: "old"}]});
  const listener = vi.fn(); session.subscribe(listener);
  expect(await session.replaceAll({query: "old", replacement: "new", within: "workbook"})).toEqual({ok: true, replacementCount: 2});
  expect(listener).toHaveBeenCalledTimes(1);
  for (const id of [sheetId, other]) expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("new");
  await session.undo();
  for (const id of [sheetId, other]) expect(session.snapshot().workbook.cell(id, {row: 0, col: 0})?.input).toBe("old");
  expect((await session.execute({kind: "sheet.protect", sheetId: other, definition: {permissions: DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS}})).status).toBe("committed");
  const before = session.snapshot(); listener.mockClear();
  expect(await session.replaceAll({query: "old", replacement: "new", within: "workbook"})).toMatchObject({ok: false});
  expect(session.snapshot()).toBe(before); expect(listener).not.toHaveBeenCalled();
  session.dispose();
});
it("preserves drafts and history for no-ops, missing matches and resource limits", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "same"}]});
  session.beginEdit("draft"); const before = session.snapshot();
  expect(await session.replaceAll({query: "same", replacement: "same"})).toEqual({ok: true, replacementCount: 0});
  expect(await session.replaceAll({query: "missing", replacement: "new"})).toEqual({ok: false, code: "noMatch"});
  expect(await session.replaceAll({query: "", replacement: "new"})).toEqual({ok: false, code: "empty"});
  expect(session.snapshot()).toBe(before);
  const limited = createWorkbookSession({rows: 10, cols: 10, calculationLimits: {maxExpressionSteps: 2}}, () => {});
  const limitedBefore = limited.snapshot();
  expect(await limited.replaceAll({query: "long", replacement: "x"})).toEqual({ok: false, code: "calculationLimit"});
  expect(limited.snapshot()).toBe(limitedBefore); session.dispose(); limited.dispose();
});

it("replaces localized formula vocabulary and recalculates through normal input semantics", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect((await session.execute({kind: "workbook.setSettings", settings: {functionLanguage: "fr"}})).status).toBe("committed");
  await session.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "2"}, {row: 1, col: 0, input: "4"}, {row: 0, col: 1, input: "=SOMME(A1:A2)"},
  ]});
  expect(await session.replaceAll({query: "SOMME", replacement: "MOYENNE"})).toEqual({ok: true, replacementCount: 1});
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 1})?.input).toBe("=AVERAGE(A1:A2)");
  expect(session.snapshot().workbook.findCells({query: "3", lookIn: "values", matchEntireCell: true}).map(match => match.address)).toEqual(["B1"]);
  session.dispose();
});
