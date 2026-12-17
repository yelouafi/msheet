import {describe, expect, it, vi} from "vitest";
import {createWorkbookRuntime} from "../create-workbook-runtime";
import type {WorkbookRowHeightResolver, WorkbookResolvedRowHeights} from "../row-height-resolver";
const write = (input: string) => ({kind: "cells.write" as const, sheetId: "sheet-1", writes: [{row: 0, col: 0, input}]});
const measured = (size = 52): WorkbookResolvedRowHeights => ({updates: [{sheetId: "sheet-1", writes: [{index: 0, size}]}],
  automaticRows: [{sheetId: "sheet-1", row: 0, baseSize: null, size}]});
function deferred<T>() {let resolve!: (value: T) => void; const promise = new Promise<T>(done => {resolve = done;}); return {promise, resolve};}

describe("atomic host row measurement", () => {
  it("publishes content and validated dimensions once, with exact undo/redo", async () => {
    const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {}), commits = vi.fn();
    runtime.subscribe(commits);
    const gate = deferred<WorkbookResolvedRowHeights>(), started = deferred<void>();
    runtime.attachRowHeightResolver(({before, candidate}) => {
      expect(before.cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
      expect(candidate.cell("sheet-1", {row: 0, col: 0})?.input).toBe("Hello");
      started.resolve(); return gate.promise;
    });
    const before = runtime.snapshot(), pending = runtime.execute(write("Hello"));
    await started.promise;
    expect(runtime.snapshot()).toBe(before); expect(commits).not.toHaveBeenCalled();
    gate.resolve(measured());
    const result = await pending;
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    expect(commits).toHaveBeenCalledTimes(1);
    expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBe(52);
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    runtime.dispose();
  });

  it("cancels suspended measurement without changing content or dimensions", async () => {
    const runtime = createWorkbookRuntime({}, () => {}), gate = deferred<WorkbookResolvedRowHeights>(), started = deferred<void>();
    let isCanceled = () => false;
    runtime.attachRowHeightResolver(input => {isCanceled = input.isCanceled; started.resolve(); return gate.promise;});
    const before = runtime.snapshot(), ticket = runtime.submit(write("Hello")); await started.promise;
    expect(ticket.cancel()).toBe(true); expect(isCanceled()).toBe(true);
    expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
    gate.resolve(measured()); await Promise.resolve();
    expect(runtime.snapshot()).toBe(before); runtime.dispose();
  });

  it("rejects invalid host results atomically and permits a later valid edit", async () => {
    const runtime = createWorkbookRuntime({}, () => {}), before = runtime.snapshot();
    const detach = runtime.attachRowHeightResolver(() => measured(NaN));
    await expect(runtime.execute(write("bad"))).rejects.toThrow();
    expect(runtime.snapshot()).toBe(before);
    detach(); expect((await runtime.execute(write("good"))).status).toBe("committed"); runtime.dispose();
  });

  it("restores automatic-height provenance with the corresponding history state", async () => {
    const runtime = createWorkbookRuntime({}, () => {}), seen: number[][] = [];
    runtime.attachRowHeightResolver(input => {
      seen.push(input.automaticRows.map(row => row.size));
      return measured(input.candidate.cell("sheet-1", {row: 0, col: 0})?.input === "large" ? 72 : 52);
    });
    const first = await runtime.execute(write("small")), second = await runtime.execute(write("large"));
    if (first.status !== "committed" || second.status !== "committed") throw Error("Expected commits");
    await runtime.restore(second.commit.history, "undo");
    await runtime.execute(write("branch"));
    expect(seen).toEqual([[], [52], [52]]); runtime.dispose();
  });

  it("a stale lease cannot detach a replacement grid's resolver", async () => {
    const runtime = createWorkbookRuntime({}, () => {}), first = runtime.attachRowHeightResolver(() => measured(52));
    runtime.attachRowHeightResolver(() => measured(72)); first();
    await runtime.execute(write("Hello")); expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBe(72); runtime.dispose();
  });

  it("reprepares a suspended edit against a newer published workbook", async () => {
    const runtime = createWorkbookRuntime({}, () => {}), gate = deferred<WorkbookResolvedRowHeights>(), started = deferred<void>();
    const calls: number[] = [];
    const resolver: WorkbookRowHeightResolver = input => {
      calls.push(input.before.revision);
      if (calls.length === 1) {started.resolve(); return gate.promise;}
      return measured(72);
    };
    const detach = runtime.attachRowHeightResolver(resolver);
    const pending = runtime.execute(write("Hello")); await started.promise;
    detach();
    await runtime.execute({kind: "sheet.rename", sheetId: "sheet-1", name: "Renamed"});
    // The restarted preparation intentionally uses the currently attached host.
    gate.resolve(measured(52));
    expect((await pending).status).toBe("committed");
    expect(runtime.snapshot().sheet("sheet-1").name).toBe("Renamed");
    expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBeUndefined();
    expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("Hello");
    runtime.dispose();
  });
});

it("refreshes current dimensions with no authored command and rejects forged refresh requests", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  await runtime.execute(write("loaded"));
  const before = runtime.snapshot();
  const resolver: WorkbookRowHeightResolver = input => {expect(input.command).toBeNull(); expect(input.before.document()).toEqual(input.candidate.document()); return measured();};
  runtime.attachRowHeightResolver(resolver);
  const refresh = runtime.refreshRowHeights();
  expect((await refresh.result)).toMatchObject({status: "committed", commit: {historyTransparent: true}});
  expect(before.sheet("sheet-1").rowHeights[0]).toBeUndefined();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("loaded");
  expect((await runtime.refreshRowHeights().result).status).toBe("unchanged");
  const current = runtime.snapshot();
  // @ts-expect-error A serialized command cannot manufacture trusted host identity.
  expect(await runtime.execute({kind: "runtime.refreshRowHeights", request: {}})).toMatchObject({status: "rejected", code: "invalidRowHeightRefresh"});
  expect(runtime.snapshot()).toBe(current); runtime.dispose();
});

it("cancels one refresh without canceling an independently submitted edit", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), started = deferred<void>(), gate = deferred<WorkbookResolvedRowHeights>();
  runtime.attachRowHeightResolver(input => {if (!input.command) {started.resolve(); return gate.promise;} return measured(72);});
  const before = runtime.snapshot(), refresh = runtime.refreshRowHeights(); await started.promise;
  expect(runtime.pendingCommandCount()).toBe(0);
  expect(refresh.cancel()).toBe(true);
  expect(await refresh.result).toMatchObject({status: "rejected", code: "canceled"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(write("edit"))).status).toBe("committed");
  gate.resolve(measured(52)); await Promise.resolve();
  expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBe(72); runtime.dispose();
});

it("rebases captured cell revision guards only across uninterrupted geometry refreshes", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const initial = runtime.snapshot();
  let height = 52; runtime.attachRowHeightResolver(() => measured(height));
  await runtime.refreshRowHeights().result; height = 72; await runtime.refreshRowHeights().result;
  const edited = await runtime.execute({...write("edit"), expectedRevision: initial.revision});
  expect(edited.status).toBe("committed"); if (edited.status !== "committed") throw Error("Expected edit");
  expect(await runtime.execute({...write("stale"), expectedRevision: initial.revision})).toMatchObject({status: "rejected"});
  await runtime.restore(edited.commit.history, "undo");
  expect(await runtime.execute({...write("still stale"), expectedRevision: initial.revision})).toMatchObject({status: "rejected"});
  runtime.dispose();
});

it("reprepares a pending guarded edit after a refresh and ignores its obsolete measurement", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), started = deferred<void>(), gate = deferred<WorkbookResolvedRowHeights>();
  const revision = runtime.snapshot().revision;
  let edits = 0;
  runtime.attachRowHeightResolver(input => {
    if (!input.command) return measured(60);
    if (++edits === 1) {started.resolve(); return gate.promise;}
    return measured(72);
  });
  const edit = runtime.execute({...write("guarded"), expectedRevision: revision}); await started.promise;
  expect((await runtime.refreshRowHeights().result).status).toBe("committed");
  expect((await edit).status).toBe("committed");
  gate.resolve(measured(52)); await Promise.resolve();
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("guarded");
  expect(runtime.snapshot().sheet("sheet-1").rowHeights[0]).toBe(72);
  expect(edits).toBe(2); runtime.dispose();
});
