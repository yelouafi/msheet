import {expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../create-workbook-runtime";
import type {WorkbookResolvedRowHeights} from "../row-height-resolver";
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
const measured = (size: number): WorkbookResolvedRowHeights => ({updates: [{sheetId: "sheet-1", writes: [{index: 0, size}]}],
  automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size}]});
function deferred<T>() {let resolve!: (value: T) => void; const promise = new Promise<T>(done => {resolve = done;}); return {promise, resolve};}

it("measures the historical target before one atomic restoration publication", async () => {
  const error = vi.fn(), runtime = createWorkbookRuntime({}, error);
  await runtime.execute(write("first")); const previous = runtime.snapshot();
  const edit = await runtime.execute(write("second")); if (edit.status !== "committed") throw Error("Expected edit");
  const current = runtime.snapshot(), gate = deferred<WorkbookResolvedRowHeights>(), started = deferred<void>();
  runtime.attachRowHeightResolver(input => {
    expect(input.command).toBeNull(); expect(input.before).toBe(current);
    expect(input.candidate.cell("sheet-1", {row: 0, col: 0})?.input).toBe("first");
    started.resolve(); return gate.promise;
  });
  const listener = vi.fn(); runtime.subscribe(listener);
  const restore = runtime.restoreWithRowHeightRefresh(edit.commit.history, "undo"); await started.promise;
  expect(runtime.snapshot()).toBe(current); expect(listener).not.toHaveBeenCalled();
  gate.resolve(measured(72)); const result = await restore;
  if (result.status !== "committed") throw Error("Expected restoration");
  expect(listener).toHaveBeenCalledTimes(1);
  expect(result.commit.origin).toEqual({kind: "restore", change: edit.commit.history, direction: "undo"});
  expect(result.commit.historyRefresh).toBeDefined();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("first");
  expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBe(72);
  expect(previous.sheet("sheet-1").rowHeights[0]).toBeUndefined();
  // Plain restoration retains its exact original contract.
  await runtime.restore(result.commit.historyRefresh!, "undo");
  expect(runtime.snapshot().document()).toEqual(previous.document());
  expect(error).not.toHaveBeenCalled(); runtime.dispose();
});

it.each(["cancel", "invalid", "stale"] as const)("rejects %s measurement without exposing the historical target", async mode => {
  const runtime = createWorkbookRuntime({}, () => {}); await runtime.execute(write("first"));
  const edit = await runtime.execute(write("second")); if (edit.status !== "committed") throw Error("Expected edit");
  const current = runtime.snapshot(), gate = deferred<WorkbookResolvedRowHeights>(), started = deferred<void>();
  runtime.attachRowHeightResolver(input => {if (input.command) return measured(52); started.resolve(); return gate.promise;});
  const pending = runtime.restoreWithRowHeightRefresh(edit.commit.history, "undo"); await started.promise;
  if (mode === "cancel") {
    expect(runtime.cancelPendingCommands()).toBe(true);
    expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
    gate.resolve(measured(72)); expect(runtime.snapshot()).toBe(current);
  } else if (mode === "invalid") {
    gate.resolve(measured(NaN)); await expect(pending).rejects.toThrow(); expect(runtime.snapshot()).toBe(current);
  } else {
    expect((await runtime.execute(write("newer"))).status).toBe("committed");
    const latest = runtime.snapshot();
    expect(await pending).toMatchObject({status: "rejected", code: "stale"});
    gate.resolve(measured(72)); await Promise.resolve(); expect(runtime.snapshot()).toBe(latest);
  }
  runtime.dispose();
});
