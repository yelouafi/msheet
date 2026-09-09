import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";
import {synchronousPivotComputationExecutor} from "@msheet/pivot";
import {CommandCoordinator, type Preparation} from "../internal/command-coordinator";
function deferred<T>() {
  let resolve!: (value: T) => void;
  const promise = new Promise<T>(yes => {resolve = yes;});
  return {promise, resolve};
}
type State = {value: number};
it("cancels queued submissions before preparation and leaves following commands usable", async () => {
  const prepare = vi.fn((_base, value: number) => ({status: "prepared" as const, state: {value}}));
  const coordinator = new CommandCoordinator<State, number>({value: 0}, prepare, () => {});
  const first = coordinator.submit(1), second = coordinator.submit(2);
  expect(first.cancel()).toBe(true); expect(first.cancel()).toBe(false);
  expect(await first.result).toMatchObject({status: "rejected", code: "canceled"});
  expect((await second.result).status).toBe("committed");
  expect(second.cancel()).toBe(false); expect(prepare).toHaveBeenCalledTimes(1);
  expect(coordinator.read().state.value).toBe(2);
});
it("cancels only the selected pending command and ignores its late unsafe output", async () => {
  const jobs = [deferred<Preparation<State>>(), deferred<Preparation<State>>()], cancels = [vi.fn(), vi.fn()];
  const coordinator = new CommandCoordinator<State, number>({value: 0}, (_base, id) => ({status: "pending", result: jobs[id].promise, cancel: cancels[id]}), () => {});
  const first = coordinator.submit(0), second = coordinator.submit(1);
  await vi.waitFor(() => expect(coordinator.pendingCommandCount()).toBe(2));
  expect(second.cancel()).toBe(true); expect(coordinator.pendingCommandCount()).toBe(1);
  expect(await second.result).toMatchObject({code: "canceled"});
  expect(cancels[0]).not.toHaveBeenCalled(); expect(cancels[1]).toHaveBeenCalledOnce();
  const getter = vi.fn();
  jobs[1].resolve(Object.defineProperty({status: "prepared"}, "state", {get: getter}) as Preparation<State>);
  jobs[0].resolve({status: "prepared", state: {value: 3}});
  expect((await first.result).status).toBe("committed");
  expect(getter).not.toHaveBeenCalled(); expect(coordinator.read().state.value).toBe(3);
  expect(first.cancel()).toBe(false); expect(second.cancel()).toBe(false);
});
it("does not let a publication observer cancel an already committed submission", async () => {
  const coordinator = new CommandCoordinator<State, number>({value: 0}, (_base, value) => ({status: "prepared", state: {value}}), () => {});
  const ticket = coordinator.submit(1), canceled: boolean[] = [];
  coordinator.subscribe(() => canceled.push(ticket.cancel()));
  expect((await ticket.result).status).toBe("committed"); expect(canceled).toEqual([false]);
  expect(coordinator.read().state.value).toBe(1);
});
it("cancels a command during synchronous re-preparation without publishing its candidate", async () => {
  const completion = deferred<Preparation<State>>();
  let cancel = () => false;
  const coordinator = new CommandCoordinator<State, "compute" | "write">({value: 0}, (_base, kind) => kind === "write"
    ? {status: "prepared", state: {value: 1}}
    : {status: "pending", result: completion.promise, cancel() {}, reprepare() {
      expect(cancel()).toBe(true); return {status: "prepared", state: {value: 99}};
    }}, () => {});
  const ticket = coordinator.submit("compute"); cancel = ticket.cancel;
  await coordinator.execute("write"); const before = coordinator.read();
  completion.resolve({status: "prepared", state: {value: 2}});
  expect(await ticket.result).toMatchObject({code: "canceled"});
  await Promise.resolve(); expect(coordinator.read()).toBe(before); expect(coordinator.pendingCommandCount()).toBe(0);
});
it("keeps cancellation attached to the replacement task after re-preparation", async () => {
  const first = deferred<Preparation<State>>(), second = deferred<Preparation<State>>(), started = deferred<void>(), cancel = vi.fn();
  const coordinator = new CommandCoordinator<State, "compute" | "write">({value: 0}, (_base, kind) => kind === "write"
    ? {status: "prepared", state: {value: 1}}
    : {status: "pending", result: first.promise, cancel() {}, reprepare() {started.resolve(); return {status: "pending", result: second.promise, cancel};}}, () => {});
  const ticket = coordinator.submit("compute"); await coordinator.execute("write");
  first.resolve({status: "prepared", state: {value: 2}});
  await started.promise;
  expect(ticket.cancel()).toBe(true); expect(cancel).toHaveBeenCalledOnce();
  expect(await ticket.result).toMatchObject({code: "canceled"});
  second.resolve({status: "prepared", state: {value: 3}}); await Promise.resolve();
  expect(coordinator.read().state.value).toBe(1); expect(coordinator.pendingCommandCount()).toBe(0);
});
it("disposal settles queued tickets and retires their cancellation authority", async () => {
  const prepare = vi.fn(() => ({status: "prepared" as const, state: {value: 1}}));
  const coordinator = new CommandCoordinator<State, number>({value: 0}, prepare, () => {});
  const ticket = coordinator.submit(1); coordinator.dispose();
  expect(await ticket.result).toMatchObject({code: "disposed"}); expect(ticket.cancel()).toBe(false);
  expect(prepare).not.toHaveBeenCalled();
});

it("cancels one public Pivot submission while another completes with exact history", async () => {
  const releases: (() => void)[] = [], cancellations: number[] = [];
  let hold = false, request = 0;
  const runtime = createWorkbookRuntime({rows: 20, cols: 10, pivotComputationExecutor: {execute(input, options) {
    const id = request++, execution = synchronousPivotComputationExecutor.execute(input, options);
    const gate = hold ? new Promise<void>(resolve => releases.push(resolve)) : Promise.resolve();
    return {result: Promise.all([execution.result, gate]).then(([output]) => output),
      get allocatedCells() {return execution.allocatedCells;}, cancel() {cancellations.push(id); execution.cancel();}};
  }}}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "Amount"}, {row: 1, col: 0, input: "3"}]});
  const definition = {rowFieldIds: [], columnFieldIds: [], filters: [], measures: [{id: "sum", sourceFieldId: "amount", caption: "Sum", summarizeBy: "sum" as const}]};
  for (const row of [4, 10]) expect((await runtime.execute({kind: "pivot.create", name: `Report ${row}`, sheetId: "sheet-1", anchor: {row, col: 0}, definition,
    source: {kind: "range", sheetId: "sheet-1", range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, fieldIds: ["amount"], refreshPolicy: "manual"}})).status).toBe("committed");
  const before = runtime.snapshot(), firstRequest = request; hold = true;
  const first = runtime.submit({kind: "pivot.refresh", pivotIds: ["pivot-1"]});
  const second = runtime.submit({kind: "pivot.refresh", pivotIds: ["pivot-2"]});
  await vi.waitFor(() => expect(releases).toHaveLength(2));
  expect(first.cancel()).toBe(true); expect(await first.result).toMatchObject({code: "canceled"});
  expect(runtime.pendingCommandCount()).toBe(1); expect(cancellations).toEqual([firstRequest]);
  hold = false; releases[1](); const result = await second.result;
  expect(result.status).toBe("committed"); expect(second.cancel()).toBe(false);
  if (result.status !== "committed") throw Error(result.status);
  const after = runtime.snapshot().document();
  expect(after.results.pivots["pivot-1"]).toEqual(before.document().results.pivots["pivot-1"]);
  expect(after.results.pivots["pivot-2"].resultRevision).toBe(before.document().results.pivots["pivot-2"].resultRevision + 1);
  releases[0](); await Promise.resolve(); await Promise.resolve(); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") {expect(loaded.runtime.snapshot().document()).toEqual(after); loaded.runtime.dispose();}
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  runtime.dispose();
});

it.each([false, true])("honors cancellation reentered during initial preparation with pending=%s", async pending => {
  const completion = deferred<Preparation<State>>(), hostCancel = vi.fn();
  let cancelTicket = () => false;
  const coordinator = new CommandCoordinator<State, number>({value: 0}, () => {
    expect(cancelTicket()).toBe(true);
    return pending ? {status: "pending", result: completion.promise, cancel: hostCancel}
      : {status: "prepared", state: {value: 1}};
  }, () => {});
  const ticket = coordinator.submit(1); cancelTicket = ticket.cancel;
  expect(await ticket.result).toMatchObject({code: "canceled"});
  expect(hostCancel).toHaveBeenCalledTimes(pending ? 1 : 0);
  expect(coordinator.pendingCommandCount()).toBe(0); expect(coordinator.read().state.value).toBe(0);
  completion.resolve({status: "prepared", state: {value: 99}}); await Promise.resolve();
  expect(coordinator.read().state.value).toBe(0); expect(ticket.cancel()).toBe(false);
});
