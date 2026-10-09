import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
import { getWorkbookToolbarMergeReadModel } from "../workbook-toolbar-merges";

it("requires an explicit discard descriptor and restores covered content through history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 1, col: 1, input: "Keep until confirmed"}]});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]});
  const model = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(model.primary).toMatchObject({enabled: true, requiresDiscard: true});
  expect((await session.execute(model.primary.command!)).status).toBe("rejected");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("Keep until confirmed");
  expect((await session.execute(model.primary.discardCommand!)).status).toBe("committed");
  const merged = getWorkbookToolbarMergeReadModel(session.snapshot());
  expect(merged.primary).toMatchObject({active: true, enabled: true, command: {kind: "cells.unmerge"}});
  await session.undo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})?.input).toBe("Keep until confirmed");
  await session.redo();
  expect((await session.execute(merged.primary.command!)).status).toBe("committed");
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(false);
  session.dispose();
});

it("disables merging while editing or selecting multiple areas", () => {
  const session = createWorkbookSession({}, () => {});
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}]});
  session.beginEdit();
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).options).toHaveLength(3);
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).options.every(option => !option.enabled)).toBe(true);
  session.cancelEdit();
  session.select("sheet-1", {activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 1, col: 1}}, {start: {row: 3, col: 3}, end: {row: 3, col: 3}}]});
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).options).toHaveLength(3);
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).options.every(option => !option.enabled && option.command === null)).toBe(true);
  session.dispose();
});
it("rejects an old discard confirmation after an earlier queued edit commits", async () => {
  const session = createWorkbookSession({}, () => {}); await session.pasteText("1\t2");
  const command = getWorkbookToolbarMergeReadModel(session.snapshot()).primary.discardCommand!;
  const edit = session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "new content"}]});
  const merge = session.execute(command);
  await edit; expect(await merge).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 1})?.input).toBe("new content");
  expect(getWorkbookToolbarMergeReadModel(session.snapshot()).hasMerge).toBe(false);
  session.dispose();
});
