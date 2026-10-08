import { expect, it, vi } from "vitest";
import { WorkbookRuntime, type WorkbookCommit } from "../WorkbookRuntime";

const write = {kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "7"}]};

it("shares one immutable semantic commit between observers and the command result", async () => {
  const report = vi.fn(), runtime = new WorkbookRuntime({}, report), before = runtime.snapshot();
  const observed: WorkbookCommit[] = [];
  runtime.subscribe(commit => {
    observed.push(commit);
    expect(runtime.snapshot()).toBe(commit.after);
    expect(commit.before).toBe(before);
  });
  const result = await runtime.execute(write);
  expect(result.status).toBe("committed");
  if (result.status !== "committed") throw new Error("Expected commit");
  expect(observed).toHaveLength(1);
  expect(report).not.toHaveBeenCalled();
  expect(result.commit).toBe(observed[0]);
  expect(result.commit.after).toBe(runtime.snapshot());
  expect(result.commit.after.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  expect(result.commit.before.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(Object.keys(result.commit).sort()).toEqual(["after", "before", "history", "origin", "structure"]);
  for (const snapshot of [result.commit.before, result.commit.after]) {
    expect(snapshot).not.toHaveProperty("state");
    expect(typeof snapshot.document).toBe("function");
    expect(snapshot).not.toHaveProperty("calculation");
    expect(snapshot).not.toHaveProperty("identities");
  }
  expect(Object.keys(result.commit.history)).toEqual([]);
  expect(Object.isFrozen(result)).toBe(true);
  expect(Object.isFrozen(result.commit)).toBe(true);
});

it("returns the existing snapshot for no-ops without emitting a commit", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), before = runtime.snapshot(), listener = vi.fn();
  runtime.subscribe(listener);
  const result = await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: true});
  expect(result.status).toBe("unchanged");
  if (result.status !== "unchanged") throw new Error("Expected unchanged");
  expect(result.snapshot).toBe(before);
  expect(Object.keys(result).sort()).toEqual(["snapshot", "status"]);
  expect(runtime.snapshot()).toBe(before);
  expect(listener).not.toHaveBeenCalled();
});

it("preserves opaque history validation and publishes fresh snapshots for exact restoration", async () => {
  const runtime = new WorkbookRuntime({}, () => {}), foreign = new WorkbookRuntime({}, () => {});
  const result = await runtime.execute(write);
  if (result.status !== "committed") throw new Error("Expected commit");
  expect((await foreign.restore(result.commit.history, "undo"))).toMatchObject({status: "rejected", code: "foreign"});
  expect((await runtime.restore({...result.commit.history}, "undo"))).toMatchObject({status: "rejected", code: "foreign"});
  const undo = await runtime.restore(result.commit.history, "undo");
  if (undo.status !== "committed") throw new Error("Expected undo");
  expect(undo.commit.before).toBe(result.commit.after);
  expect(undo.commit.after.revision).toBeGreaterThan(result.commit.after.revision);
  expect(undo.commit.after.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
  expect(result.commit.after.cell("sheet-1", {row: 0, col: 0})?.value).toEqual({kind: "number", value: 7});
  const redo = await runtime.restore(result.commit.history, "redo");
  if (redo.status !== "committed") throw new Error("Expected redo");
  expect(redo.commit.before).toBe(undo.commit.after);
  expect(redo.commit.after.cell("sheet-1", {row: 0, col: 0})).toEqual(result.commit.after.cell("sheet-1", {row: 0, col: 0}));
});

it("isolates observer failures while preserving duplicate-listener and unsubscribe behavior", async () => {
  const report = vi.fn(), runtime = new WorkbookRuntime({}, report), failure = new Error("Observer failure");
  const bad = () => {throw failure;}, good = vi.fn();
  runtime.subscribe(bad);
  const unsubscribe = runtime.subscribe(good);
  runtime.subscribe(good);
  const result = await runtime.execute(write);
  expect(result.status).toBe("committed");
  expect(good).toHaveBeenCalledTimes(1);
  expect(report).toHaveBeenCalledExactlyOnceWith(failure);
  unsubscribe();
  await runtime.execute({kind: "sheet.setGridlines", sheetId: "sheet-1", visible: false});
  expect(good).toHaveBeenCalledTimes(1);
  expect(report).toHaveBeenCalledTimes(2);
});
