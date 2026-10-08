import { expect, it } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { WorkbookHistoryTimeline } from "@msheet/session";
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});

it("owns exact history from published runtime commits and serializes concurrent undo/redo", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), timeline = new WorkbookHistoryTimeline(runtime, () => {});
  await runtime.execute(write("10"));
  const first = runtime.snapshot();
  await runtime.execute(write("10"));
  await runtime.execute({...write("invalid"), sheetId: "missing"});
  expect(timeline.snapshot()).toEqual({undoDepth: 1, redoDepth: 0});
  await runtime.execute(write("20"));
  expect(timeline.snapshot()).toEqual({undoDepth: 2, redoDepth: 0});
  const retained = timeline.snapshot();
  await Promise.all([timeline.undo(), timeline.undo()]);
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(timeline.snapshot()).toEqual({undoDepth: 0, redoDepth: 2});
  expect(retained).toEqual({undoDepth: 2, redoDepth: 0});
  await timeline.redo();
  expect(runtime.snapshot().document()).toEqual(first.document());
  await runtime.execute(write("30"));
  expect(timeline.snapshot()).toEqual({undoDepth: 2, redoDepth: 0});
  expect(await timeline.redo()).toBeNull();
  timeline.dispose();
});

it("handles observer-triggered edits during undo without recording the restoration as an edit", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), timeline = new WorkbookHistoryTimeline(runtime, () => {});
  await runtime.execute(write("10"));
  let followup: ReturnType<typeof runtime.execute> | undefined;
  runtime.subscribe(commit => { if (commit.origin.kind === "restore") followup = runtime.execute(write("30")); });
  await timeline.undo();
  await followup;
  expect(timeline.snapshot()).toEqual({undoDepth: 1, redoDepth: 0});
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("30");
  timeline.dispose();
});

it("isolates observers, limits retained entries, and drops unknown restored chains", async () => {
  const errors: unknown[] = [], runtime = createWorkbookRuntime({}, () => {});
  const timeline = new WorkbookHistoryTimeline(runtime, error => errors.push(error), 1);
  const failure = new Error("observer");
  timeline.subscribe(() => {throw failure;});
  const first = await runtime.execute(write("10"));
  await runtime.execute(write("20"));
  expect(timeline.snapshot().undoDepth).toBe(1);
  await timeline.undo();
  expect(timeline.snapshot()).toEqual({undoDepth: 0, redoDepth: 1});
  if (first.status !== "committed") throw new Error("Expected edit");
  await runtime.restore(first.commit.history, "undo");
  expect(timeline.snapshot()).toEqual({undoDepth: 0, redoDepth: 0});
  expect(errors).toEqual([failure, failure, failure, failure]);
  timeline.dispose();
  await expect(timeline.undo()).rejects.toThrow("disposed");
  await runtime.execute(write("40"));
  expect(timeline.snapshot()).toEqual({undoDepth: 0, redoDepth: 0});
});

it("does not apply an old queued undo to a new timeline after clear", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), history = new WorkbookHistoryTimeline(runtime, () => {});
  await runtime.execute(write("10"));
  const pending = history.undo();
  history.clear();
  await runtime.execute(write("20"));
  expect(await pending).toBeNull();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("20");
  expect(history.snapshot()).toEqual({undoDepth: 1, redoDepth: 0});
  await history.undo();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  expect(history.snapshot()).toEqual({undoDepth: 0, redoDepth: 1});
  history.dispose();
});

it("preserves the new history head when a direct workbook edit overtakes restoration", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), history = new WorkbookHistoryTimeline(runtime, () => {});
  await runtime.execute(write("10"));
  const pendingUndo = history.undo();
  await runtime.execute(write("20"));
  expect(await pendingUndo).toMatchObject({status: "rejected", code: "stale"});
  expect(history.snapshot()).toEqual({undoDepth: 2, redoDepth: 0});
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("20");
  await history.undo();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  expect(history.snapshot()).toEqual({undoDepth: 1, redoDepth: 1});
  history.dispose();
});
