import { expect, it } from "vitest";
import { createWorkbookRuntime } from "@msheet/workbook-runtime";
import { WorkbookCommandOwner } from "@msheet/session";
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});

it("orders queued edits and history operations while capturing inputs at submission", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), owner = new WorkbookCommandOwner(runtime, () => {});
  const command = write("10"), first = owner.execute(command);
  command.writes[0].input = "999";
  const second = owner.execute(write("20")), undo = owner.undo(), redo = owner.redo();
  const results = await Promise.all([first, second, undo, redo]);
  expect(results.map(result => result?.status)).toEqual(["committed", "committed", "committed", "committed"]);
  expect(owner.history()).toEqual({undoDepth: 2, redoDepth: 0});
  await owner.undo();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  owner.dispose();
});

it("orders a new edit after undo and clears redo without a stale restoration race", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), owner = new WorkbookCommandOwner(runtime, () => {});
  await owner.execute(write("10"));
  const undo = owner.undo(), edit = owner.execute(write("20"));
  expect((await undo)?.status).toBe("committed");
  expect((await edit).status).toBe("committed");
  expect(owner.history()).toEqual({undoDepth: 1, redoDepth: 0});
  await owner.undo();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  owner.dispose();
});

it("keeps rejected capture and semantic commands from poisoning the queue", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), owner = new WorkbookCommandOwner(runtime, () => {});
  const bad = write("10");
  Object.defineProperty(bad.writes[0], "input", {get() {throw new Error("Getter must not run");}});
  await expect(owner.execute(bad)).rejects.toThrow("accessors");
  expect((await owner.execute({...write("10"), sheetId: "missing"})).status).toBe("rejected");
  expect((await owner.execute(write("20"))).status).toBe("committed");
  const clear = owner.clearHistory(), edit = owner.execute(write("30"));
  await clear; await edit;
  expect(owner.history()).toEqual({undoDepth: 1, redoDepth: 0});
  const pending = owner.execute(write("40"));
  owner.dispose();
  await expect(pending).rejects.toThrow("disposed");
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("30");
});

it("queues edits requested by history observers after the current restoration", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), owner = new WorkbookCommandOwner(runtime, () => {});
  await owner.execute(write("10"));
  let followup: ReturnType<typeof owner.execute> | undefined;
  const unsubscribe = owner.subscribeHistory(state => {
    if (state.redoDepth === 1) followup = owner.execute(write("30"));
  });
  expect((await owner.undo())?.status).toBe("committed");
  expect((await followup)?.status).toBe("committed");
  expect(owner.history()).toEqual({undoDepth: 1, redoDepth: 0});
  unsubscribe();
  await owner.undo();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  owner.dispose();
});
