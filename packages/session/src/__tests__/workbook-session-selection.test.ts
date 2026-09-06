import { expect, it } from "vitest";
import { createWorkbookSession } from "../workbook-session";
const range = (row: number, col: number) => ({activeCell: {row, col}, ranges: [{start: {row, col}, end: {row: row + 1, col: col + 1}}]});

it("owns multi-range selections without changing workbook revision or history", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), before = session.snapshot();
  const input = range(2, 3); input.ranges.push({start: {row: 7, col: 8}, end: {row: 6, col: 7}});
  session.select("sheet-1", input);
  input.activeCell.row = 9;
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 3});
  expect(session.snapshot().selection.ranges).toHaveLength(2);
  expect(session.snapshot().workbook).toBe(before.workbook);
  expect(session.snapshot().history).toBe(before.history);
  expect(before.selection.activeCell).toEqual({row: 0, col: 0});
  expect(Object.isFrozen(session.snapshot().selection.ranges[0])).toBe(true);
  expect(() => session.select("sheet-1", range(9, 9))).toThrow("outside");
  session.dispose();
});

it("moves selection to a visible sheet in the same publication when its sheet is hidden or deleted", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "sheet.create", name: "Second"});
  session.select("sheet-2", range(3, 4));
  const before = session.snapshot(), events: string[] = [];
  session.subscribe(snapshot => {events.push(snapshot.activeSheetId); expect(snapshot.workbook.sheet(snapshot.activeSheetId).visibility).toBe("visible");});
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
  expect(events).toEqual(["sheet-1"]);
  expect(session.snapshot().selection.activeCell).toEqual({row: 0, col: 0});
  expect(before.activeSheetId).toBe("sheet-2");
  expect(() => session.select("sheet-2", range(1, 1))).toThrow("visible");
  await session.undo();
  session.select("sheet-2", range(1, 1));
  await session.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  expect(session.snapshot().activeSheetId).toBe("sheet-1");
  session.dispose();
});

it("delivers reentrant selection events in order and ignores unchanged selections", () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {}), seen: number[] = [];
  session.subscribe(snapshot => {if (snapshot.selection.activeCell.row === 1) session.select("sheet-1", range(2, 2));});
  session.subscribe(snapshot => seen.push(snapshot.selection.activeCell.row));
  session.select("sheet-1", range(1, 1));
  expect(seen).toEqual([1, 2]);
  const before = session.snapshot();
  session.select("sheet-1", range(2, 2));
  expect(session.snapshot()).toBe(before);
  expect(seen).toEqual([1, 2]);
  session.dispose();
});

it("clamps active and range endpoints atomically when the worksheet shrinks", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", range(8, 8));
  const before = session.snapshot();
  expect((await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 6, count: 4})).status).toBe("committed");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 5, col: 8}, ranges: [{start: {row: 5, col: 8}, end: {row: 5, col: 9}}]});
  expect(before.selection.activeCell).toEqual({row: 8, col: 8});
  session.select("sheet-1", session.snapshot().selection);
  session.dispose();
});

it("restores sheet and multi-range selection with workbook undo and redo in one notification", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  await session.execute({kind: "sheet.create", name: "Second"});
  const input = range(3, 4); input.ranges.push({start: {row: 7, col: 8}, end: {row: 6, col: 7}});
  session.select("sheet-2", input);
  const before = session.snapshot();
  await session.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  const deleted = session.snapshot();
  session.select("sheet-1", range(1, 1));
  const events: ReturnType<typeof session.snapshot>[] = [];
  session.subscribe(snapshot => events.push(snapshot));
  await session.undo();
  expect(events).toHaveLength(1);
  expect(events[0].activeSheetId).toBe("sheet-2");
  expect(events[0].selection).toEqual(before.selection);
  expect(events[0].workbook.document()).toEqual(before.workbook.document());
  expect(events[0].history).toEqual({undoDepth: 1, redoDepth: 1});
  await session.redo();
  expect(events).toHaveLength(2);
  expect(events[1].activeSheetId).toBe(deleted.activeSheetId);
  expect(events[1].selection).toEqual(deleted.selection);
  expect(events[1].workbook.document()).toEqual(deleted.workbook.document());
  session.dispose();
});

it("restores selection before grid clamping and retains it across repeated undo/redo", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", range(8, 8));
  const before = session.snapshot().selection;
  await session.execute({kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 6, count: 4});
  const after = session.snapshot().selection;
  for (let index = 0; index < 2; index++) {
    await session.undo();
    expect(session.snapshot().selection).toEqual(before);
    await session.redo();
    expect(session.snapshot().selection).toEqual(after);
  }
  session.dispose();
});

it("remembers each sheet selection through activation, hiding and exact history restoration", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", range(2, 3));
  await session.execute({kind: "sheet.create", name: "Second"});
  session.select("sheet-2", range(4, 5));
  session.activateSheet("sheet-1");
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 3});
  session.activateSheet("sheet-2");
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 5});
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
  expect(session.snapshot().selection.activeCell).toEqual({row: 2, col: 3});
  expect(() => session.activateSheet("sheet-2")).toThrow("visible");
  await session.undo();
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 5});
  session.activateSheet("sheet-1");
  await session.execute({kind: "sheet.delete", sheetId: "sheet-2"});
  await session.undo();
  session.activateSheet("sheet-2");
  expect(session.snapshot().selection.activeCell).toEqual({row: 4, col: 5});
  session.dispose();
});

it("rebases active and inactive sheet selections through ordered splices and exact history", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", range(4, 3));
  await session.execute({kind: "sheet.create", name: "Second"});
  session.activateSheet("sheet-2");
  const result = await session.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 2, count: 3},
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "column", operation: "delete", index: 1, count: 2},
  ]});
  expect(result.status).toBe("committed");
  session.activateSheet("sheet-1");
  expect(session.snapshot().selection).toEqual({activeCell: {row: 7, col: 1}, ranges: [{start: {row: 7, col: 1}, end: {row: 8, col: 2}}]});
  await session.undo();
  session.activateSheet("sheet-1");
  expect(session.snapshot().selection).toEqual(range(4, 3));
  await session.redo();
  session.activateSheet("sheet-1");
  expect(session.snapshot().selection.activeCell).toEqual({row: 7, col: 1});
  session.dispose();
});

it("clamps a deleted tail before a later insertion in the same batch", async () => {
  const session = createWorkbookSession({rows: 10, cols: 10}, () => {});
  session.select("sheet-1", range(8, 2));
  await session.execute({kind: "workbook.batch", commands: [
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "delete", index: 6, count: 4},
    {kind: "sheet.spliceAxis", sheetId: "sheet-1", axis: "row", operation: "insert", index: 6, count: 2},
  ]});
  expect(session.snapshot().selection.activeCell).toEqual({row: 5, col: 2});
  expect(session.snapshot().selection.ranges[0]).toEqual({start: {row: 5, col: 2}, end: {row: 5, col: 3}});
  await session.undo();
  expect(session.snapshot().selection).toEqual(range(8, 2));
  session.dispose();
});

it("hides the active sheet toward its next visible neighbor and restores remembered selection", async () => {
  const session = createWorkbookSession({}, () => {});
  for (const name of ["Second", "Hidden", "Fourth"]) await session.execute({kind: "sheet.create", name});
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-3", visibility: "hidden"});
  session.select("sheet-4", range(6, 2));
  session.select("sheet-2", range(3, 1));
  const before = session.snapshot();
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-2", visibility: "hidden"});
  expect(session.snapshot()).toMatchObject({activeSheetId: "sheet-4", selection: {activeCell: {row: 6, col: 2}}});
  await session.undo();
  expect(session.snapshot().activeSheetId).toBe(before.activeSheetId);
  expect(session.snapshot().selection).toEqual(before.selection);
  await session.redo();
  expect(session.snapshot().activeSheetId).toBe("sheet-4");
  session.dispose();
});

it("hides the last visible tab toward the preceding visible neighbor", async () => {
  const session = createWorkbookSession({}, () => {});
  for (const name of ["Second", "Third"]) await session.execute({kind: "sheet.create", name});
  session.activateSheet("sheet-3");
  await session.execute({kind: "sheet.setVisibility", sheetId: "sheet-3", visibility: "hidden"});
  expect(session.snapshot().activeSheetId).toBe("sheet-2");
  session.dispose();
});
