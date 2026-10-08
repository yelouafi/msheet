import { expect, it, vi } from "vitest";
import { WorkbookHistoryTimeline, type HistoryTimelineCommit } from "../workbook-history-timeline";

it("keeps the timeline intact on restoration failure and recovers its request queue", async () => {
  let listener!: (commit: HistoryTimelineCommit<object>) => void;
  const change = Object.freeze({}), error = new Error("restore failed");
  const restore = vi.fn(async (_change: object, _direction: "undo" | "redo") => ({status: "rejected"}));
  restore.mockRejectedValueOnce(error);
  const history = new WorkbookHistoryTimeline({subscribe: callback => {listener = callback; return () => {};}, restore}, () => {});
  listener({history: change, origin: {kind: "command"}});
  await expect(history.undo()).rejects.toBe(error);
  expect(history.snapshot()).toEqual({undoDepth: 1, redoDepth: 0});
  expect(await history.undo()).toEqual({status: "rejected"});
  expect(restore).toHaveBeenCalledTimes(2);
  expect(restore).toHaveBeenLastCalledWith(change, "undo");
  expect(history.snapshot()).toEqual({undoDepth: 1, redoDepth: 0});
  history.dispose();
});

it("does not dispatch a queued history operation after disposal", async () => {
  let listener!: (commit: HistoryTimelineCommit<object>) => void;
  const restore = vi.fn(async () => ({status: "committed"})), unsubscribe = vi.fn();
  const history = new WorkbookHistoryTimeline<object, {status: string}>({subscribe: callback => {listener = callback; return unsubscribe;}, restore}, () => {});
  listener({history: {}, origin: {kind: "command"}});
  const pending = history.undo();
  history.dispose(); history.dispose();
  await expect(pending).rejects.toThrow("disposed");
  expect(restore).not.toHaveBeenCalled();
  expect(unsubscribe).toHaveBeenCalledTimes(1);
});

it("cancels queued undo when history is cleared before a new command is recorded", async () => {
  let listener!: (commit: HistoryTimelineCommit<object>) => void;
  const restore = vi.fn(async () => ({status: "committed"}));
  const history = new WorkbookHistoryTimeline<object, {status: string}>({subscribe: callback => {listener = callback; return () => {};}, restore}, () => {});
  listener({history: {}, origin: {kind: "command"}});
  const pending = history.undo();
  history.clear();
  const next = {};
  listener({history: next, origin: {kind: "command"}});
  expect(await pending).toBeNull();
  expect(restore).not.toHaveBeenCalled();
  expect(history.snapshot()).toEqual({undoDepth: 1, redoDepth: 0});
  await history.undo();
  expect(restore).toHaveBeenCalledWith(next, "undo");
  history.dispose();
  expect(() => history.clear()).toThrow("disposed");
});
