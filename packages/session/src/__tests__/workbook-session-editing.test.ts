import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";

it("keeps drafts outside the workbook and commits through exact session history", async () => {
  const session = createWorkbookSession({}, () => {}), before = session.snapshot();
  session.beginEdit("10"); session.setEditInput("20");
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history.undoDepth).toBe(0);
  const draft = session.snapshot().editing;
  expect((await session.commitEdit())?.status).toBe("committed");
  expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("20");
  expect(draft?.input).toBe("20");
  await session.undo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  session.beginEdit("cancelled"); session.cancelEdit();
  expect(await session.commitEdit()).toBeNull();
  session.dispose();
});

it("does not clear a newer draft when an older asynchronous commit completes", async () => {
  const session = createWorkbookSession({}, () => {});
  session.beginEdit("10");
  const pending = session.commitEdit();
  session.beginEdit("new draft");
  await pending;
  expect(session.snapshot().editing?.input).toBe("new draft");
  expect(session.snapshot().editing?.status).toBe("editing");
  session.dispose();
});

it("rejects obsolete drafts atomically and retains their text for recovery", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.beginEdit("unsaved text");
  const splice = session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 1});
  const commit = session.commitEdit();
  await splice;
  expect(await commit).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot().editing).toMatchObject({input: "unsaved text", status: "editing", rejectionCode: "staleRevision"});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(session.snapshot().history.undoDepth).toBe(1);
  session.dispose();
});

it("submits the edit before notifying observers that may enqueue a following command", async () => {
  const session = createWorkbookSession({}, () => {});
  session.beginEdit("10");
  let followup: ReturnType<typeof session.execute> | undefined;
  const values: (string | undefined)[] = [];
  session.subscribe(snapshot => {
    if (snapshot.editing?.status === "committing" && !followup) followup = session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "30"}]});
    if (snapshot.workbook.revision > values.length) values.push(snapshot.workbook.cell("sheet-1", {row: 0, col: 0})?.input);
  });
  expect((await session.commitEdit())?.status).toBe("committed");
  expect((await followup)?.status).toBe("committed");
  expect(values).toEqual(["10", "30"]);
  expect(session.snapshot().history.undoDepth).toBe(2);
  await session.undo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  session.dispose();
});

it("commits to the captured edit cell and moves only after acceptance", async () => {
  const session = createWorkbookSession({}, () => {});
  session.beginEdit("10");
  const target = {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]};
  const pending = session.commitEditAndSelect("sheet-1", target);
  target.activeCell.row = 99;
  expect((await pending)?.status).toBe("committed");
  expect(session.snapshot().selection.activeCell).toEqual({row: 1, col: 0});
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  session.dispose();
});

it("does not let delayed editing navigation override a newer selection", async () => {
  const session = createWorkbookSession({}, () => {});
  const selection = (row: number) => ({activeCell: {row, col: 0}, ranges: [{start: {row, col: 0}, end: {row, col: 0}}]});
  session.beginEdit("10");
  const pending = session.commitEditAndSelect("sheet-1", selection(1));
  session.select("sheet-1", selection(5));
  await pending;
  expect(session.snapshot().selection.activeCell.row).toBe(5);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  session.dispose();
});

it("retains selection and draft on rejected commit-and-select", async () => {
  const session = createWorkbookSession({}, () => {});
  session.beginEdit("unsaved");
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 5, col: 0, input: "20"}]});
  const before = session.snapshot().selection;
  const target = {activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]};
  expect(await session.commitEditAndSelect("sheet-1", target)).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(session.snapshot().selection).toEqual(before);
  expect(session.snapshot().editing?.input).toBe("unsaved");
  session.dispose();
});

it("treats an explicit selection of the current cell as newer navigation", async () => {
  const session = createWorkbookSession({}, () => {});
  const current = session.snapshot().selection;
  session.beginEdit("10");
  const pending = session.commitEditAndSelect("sheet-1", {
    activeCell: {row: 1, col: 0}, ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
  });
  session.select("sheet-1", current);
  await pending;
  expect(session.snapshot().selection).toEqual(current);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  session.dispose();
});

it("restores the accepted edit destination on redo without recording later navigation", async () => {
  const session = createWorkbookSession({}, () => {});
  const at = (row: number) => ({activeCell: {row, col: 0}, ranges: [{start: {row, col: 0}, end: {row, col: 0}}]});
  session.beginEdit("10");
  session.subscribe(snapshot => {
    if (!snapshot.editing && snapshot.selection.activeCell.row === 1) session.select("sheet-1", at(5));
  });
  await session.commitEditAndSelect("sheet-1", at(1));
  expect(session.snapshot().selection.activeCell.row).toBe(5);
  await session.undo();
  expect(session.snapshot().selection.activeCell.row).toBe(0);
  const restored: number[] = [];
  session.subscribe(snapshot => restored.push(snapshot.selection.activeCell.row));
  await session.redo();
  expect(restored).toEqual([1, 5]);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  session.dispose();
});

it("publishes accepted edit, completed draft and destination together before following commands", async () => {
  const session = createWorkbookSession({}, () => {});
  session.beginEdit("10");
  const accepted: {row: number; editing: string | null; undo: number}[] = [];
  session.subscribe(snapshot => {
    if (snapshot.workbook.revision === 1) accepted.push({row: snapshot.selection.activeCell.row,
      editing: snapshot.editing?.status ?? null, undo: snapshot.history.undoDepth});
  });
  const edit = session.commitEditAndSelect("sheet-1", {activeCell: {row: 1, col: 0},
    ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
  const undo = session.undo();
  await edit; await undo;
  expect(accepted).toEqual([{row: 1, editing: null, undo: 1}]);
  expect(session.snapshot().selection.activeCell.row).toBe(0);
  await session.redo();
  expect(session.snapshot().selection.activeCell.row).toBe(1);
  session.dispose();
});

it("settles unchanged edits before the next command without changing earlier history", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "10"}]});
  session.beginEdit();
  const pending = session.commitEditAndSelect("sheet-1", {activeCell: {row: 1, col: 0},
    ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
  const next = session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 2, col: 0, input: "20"}]});
  expect((await pending)?.status).toBe("unchanged");
  await next;
  expect(session.snapshot().editing).toBeNull();
  expect(session.snapshot().history.undoDepth).toBe(2);
  await session.undo();
  expect(session.snapshot().selection.activeCell.row).toBe(1);
  await session.undo(); await session.redo();
  expect(session.snapshot().selection.activeCell.row).toBe(0);
  session.dispose();
});

it("rebases accepted edit navigation through observer-queued structure changes and exact history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.beginEdit("10");
  let following: ReturnType<typeof session.execute> | undefined;
  const events: {revision: number; row: number; editing: string | null}[] = [];
  session.subscribe(snapshot => {
    if (snapshot.editing?.status === "committing" && !following) following = session.execute({
      kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 0, count: 2,
    });
    if (snapshot.workbook.revision) events.push({revision: snapshot.workbook.revision,
      row: snapshot.selection.activeCell.row, editing: snapshot.editing?.status ?? null});
  });
  await session.commitEditAndSelect("sheet-1", {activeCell: {row: 1, col: 0},
    ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}]});
  await following;
  expect(events).toEqual([{revision: 1, row: 1, editing: null}, {revision: 2, row: 3, editing: null}]);
  expect(session.snapshot().workbook.cell("sheet-1", {row: 2, col: 0})?.input).toBe("10");
  await session.undo();
  expect(session.snapshot().selection.activeCell.row).toBe(1);
  await session.undo();
  expect(session.snapshot().selection.activeCell.row).toBe(0);
  await session.redo(); await session.redo();
  expect(session.snapshot().selection.activeCell.row).toBe(3);
  session.dispose();
});

it("records cross-sheet edit destinations before a following sheet deletion", async () => {
  const session = createWorkbookSession({}, () => {});
  await session.execute({kind: "sheet.create", name: "Second"});
  session.beginEdit("10");
  const edit = session.commitEditAndSelect("sheet-2", {activeCell: {row: 4, col: 2},
    ranges: [{start: {row: 4, col: 2}, end: {row: 4, col: 2}}]});
  const deletion = session.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  await edit; await deletion;
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  await session.undo();
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-2", selection: {activeCell: {row: 4, col: 2}}});
  await session.undo();
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  await session.redo();
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-2", selection: {activeCell: {row: 4, col: 2}}});
  session.dispose();
});

it("edits a merged anchor from a covered selection and restores exact content through history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "original"}]});
  await session.execute({kind: "cells.merge", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 1}}, mode: "all", coveredContent: "reject"});
  const covered = {activeCell: {row: 1, col: 1}, ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}]};
  session.select("sheet-1", covered);
  session.beginEdit();
  expect(session.snapshot().editing).toMatchObject({cell: {row: 0, col: 0}, input: "original"});
  session.setEditInput("updated");
  expect((await session.commitEdit())?.status).toBe("committed");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("updated");
  expect(session.snapshot().workbook.cell("sheet-1", {row: 1, col: 1})).toBeUndefined();
  expect(session.snapshot().selection).toEqual(covered);
  await session.undo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("original");
  await session.redo();
  expect(session.snapshot().workbook.cell("sheet-1", {row: 0, col: 0})?.input).toBe("updated");
  session.dispose();
});
