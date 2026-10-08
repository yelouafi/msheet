import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
import {createWorkbookSession, loadWorkbookSession, type WorkbookSession, type WorkbookSessionCommand} from "../../workbook-session";
const sheetId = "sheet-1";
const range = (row: number, col: number) => ({start: {row, col}, end: {row, col}});
const create = () => createWorkbookSession({rows: 8, cols: 8, formulaFunctionPacks: [aggregates]}, () => {});
async function commit(session: WorkbookSession, command: WorkbookSessionCommand, committed?: () => void) {
  const before = session.snapshot(), result = await session.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  committed?.();
  const after = session.snapshot();
  expect((await session.undo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(before.workbook.document());
  expect((await session.redo())?.status).toBe("committed");
  expect(session.snapshot().workbook.document()).toEqual(after.workbook.document());
  const loaded = loadWorkbookSession(JSON.parse(JSON.stringify(after.workbook.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.session.snapshot().workbook.document()).toEqual(after.workbook.document());}
  finally {loaded.session.dispose();}
}
const THREAD = {
  persons: [{id: "11111111-1111-4111-8111-111111111111", displayName: "Ada"}],
  comments: [{id: "22222222-2222-4222-8222-222222222222", personId: "11111111-1111-4111-8111-111111111111",
    createdAt: "2026-08-21T10:00:00.000Z", text: "Destination comment"}],
};
async function replace(unrelatedValidation: boolean, input: string) {
  const session = create();
  try {
    await commit(session, {kind: "workbook.batch", commands: [
      {kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "old"}]},
      {kind: "cells.annotate", sheetId, writes: [{row: 0, col: 0, hyperlink: {kind: "external", target: "https://stale.example.test"},
        note: {author: "Ada", text: "Destination note"}, commentThread: THREAD}]},
    ]});
    if (unrelatedValidation) await commit(session, {kind: "dataValidation.create", sheetId, definition: {ranges: [range(7, 7)],
      condition: {kind: "list", source: {kind: "literal", values: ["unrelated"]}}, invalidBehavior: "warn", allowBlank: true}});
    await commit(session, {kind: "session.pasteText", text: input});
    return session.snapshot().workbook.cell(sheetId, {row: 0, col: 0});
  } finally {session.dispose();}
}
it.each([["literal", "replacement"], ["formula", "=1+1"]] as const)("clears destination metadata on both %s replacement paths", async (_, input) => {
  const withoutValidation = await replace(false, input), withValidation = await replace(true, input);
  expect(withValidation).toEqual(withoutValidation);
  expect(withoutValidation).toMatchObject({input});
  expect(withoutValidation?.hyperlink).toBeUndefined();
  expect(withoutValidation?.note).toBeUndefined();
  expect(withoutValidation?.commentThread).toBeUndefined();
});
