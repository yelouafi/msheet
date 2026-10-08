import { expect, it } from "vitest";
import { createSelection } from "@msheet/core/selection";
import { createWorkbookSession } from "../workbook-session";

it("captures clear selection, restores content and ignores clears during editing", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  const sheetId = session.snapshot().activeSheetId;
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "first"}, {row: 2, col: 2, input: "keep"}]});
  const before = session.snapshot().workbook.document();
  const pending = session.execute({kind: "session.clearSelection", mode: "content"});
  session.select(sheetId, createSelection({row: 2, col: 2}));
  expect((await pending).status).toBe("committed");
  expect(session.snapshot().workbook.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
  expect(session.snapshot().workbook.cell(sheetId, {row: 2, col: 2})?.input).toBe("keep");
  const after = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(before);
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after);
  session.beginEdit("draft");
  const editing = session.snapshot();
  expect(await session.clearSelection("content")).toMatchObject({status: "unchanged", snapshot: editing.workbook});
  expect(session.snapshot()).toBe(editing);
  session.cancelEdit();
  expect((await session.clearSelection("content")).status).toBe("committed");
  session.dispose();
});
