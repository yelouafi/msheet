import {expect, it} from "vitest";
import {createWorkbookSession} from "../workbook-session";
import {getWorkbookAutofillReadModel, resolveWorkbookAutofillTarget} from "../workbook-autofill";
const sheetId = "sheet-1";
it("commits a captured drag, expands selection, and restores workbook history exactly", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.pasteText("1\n3");
  const source = session.snapshot(), model = getWorkbookAutofillReadModel(source)!;
  expect(getWorkbookAutofillReadModel(source)).toBe(model);
  expect(model.command.selection).toBe(source.selection);
  const preview = resolveWorkbookAutofillTarget(model, {row: 4, col: 0})!;
  expect(preview.bounds).toEqual({topLeft: {row: 0, col: 0}, bottomRight: {row: 4, col: 0}});
  expect((await session.execute(preview.command)).status).toBe("committed");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 0, col: 0}, ranges: [{start: {row: 0, col: 0}, end: {row: 4, col: 0}}]});
  expect(session.snapshot().workbook.cell(sheetId, {row: 4, col: 0})?.value).toEqual({kind: "number", value: 9});
  const after = session.snapshot().workbook.document();
  await session.undo(); expect(session.snapshot().workbook.document()).toEqual(source.workbook.document());
  await session.redo(); expect(session.snapshot().workbook.document()).toEqual(after); session.dispose();
});
it("rejects stale, displaced, editing and merged source gestures", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  const command = resolveWorkbookAutofillTarget(getWorkbookAutofillReadModel(session.snapshot())!, {row: 2, col: 0})!.command;
  session.navigate("right"); expect(await session.execute(command)).toMatchObject({status: "rejected", code: "selectionChanged"});
  session.navigate("left"); session.beginEdit(); expect(getWorkbookAutofillReadModel(session.snapshot())).toBeNull();
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "autofillUnavailable"}); session.cancelEdit();
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "changed"}]});
  expect(await session.execute(command)).toMatchObject({status: "rejected", code: "staleRevision"});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 0, col: 1}}, mode: "all", coveredContent: "reject"});
  expect(getWorkbookAutofillReadModel(session.snapshot())).toBeNull(); session.dispose();
});
it("expands unchanged blank fills without creating history and rejects invalid targets", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {}), model = getWorkbookAutofillReadModel(session.snapshot())!;
  expect(resolveWorkbookAutofillTarget(model, {row: 0, col: 0})).toBeNull();
  expect(resolveWorkbookAutofillTarget(model, {row: 20, col: 0})).toBeNull();
  expect((await session.execute(resolveWorkbookAutofillTarget(model, {row: 3, col: 0})!.command)).status).toBe("unchanged");
  expect(session.snapshot().selection.ranges[0].end.row).toBe(3); expect(session.snapshot().history.undoDepth).toBe(0);
  const fresh = getWorkbookAutofillReadModel(session.snapshot())!;
  expect(await session.execute({...fresh.command, target: {row: -1, col: 0}})).toMatchObject({status: "rejected", code: "invalidAutofillTarget"}); session.dispose();
});
it("does not expand selection on a rejected destination or after queued navigation", async () => {
  const session = createWorkbookSession({rows: 20, cols: 10}, () => {});
  await session.execute({kind: "cells.merge", sheetId, range: {start: {row: 2, col: 0}, end: {row: 2, col: 1}}, mode: "all", coveredContent: "reject"});
  const before = session.snapshot();
  expect((await session.execute(resolveWorkbookAutofillTarget(getWorkbookAutofillReadModel(before)!, {row: 3, col: 0})!.command)).status).toBe("rejected");
  expect(session.snapshot()).toBe(before);
  let queued: ReturnType<typeof session.execute> | undefined, once = false;
  session.subscribe(snapshot => {
    if (once) return; once = true;
    queued = session.execute(resolveWorkbookAutofillTarget(getWorkbookAutofillReadModel(snapshot)!, {row: 1, col: 0})!.command);
    session.navigate("right"); session.navigate("left");
  });
  await session.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "1"}]});
  expect(await queued).toMatchObject({status: "rejected", code: "selectionChanged"});
  expect(session.snapshot().workbook.cell(sheetId, {row: 1, col: 0})).toBeUndefined(); session.dispose();
});
