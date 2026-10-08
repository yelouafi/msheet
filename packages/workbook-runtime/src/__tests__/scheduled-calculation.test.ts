import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime} from "../index";

async function fixture() {
  const source = createWorkbookRuntime({rows: 600, cols: 5}, () => {});
  await source.execute({kind: "cells.write", sheetId: "sheet-1", writes:
    Array.from({length: 400}, (_, row) => ({row, col: 0, input: `=${row}+1`})),
  });
  const releases: (() => void)[] = [];
  const failures: ((error: unknown) => void)[] = [];
  const preparationScheduler = vi.fn(() => new Promise<void>((resolve, reject) => {releases.push(resolve); failures.push(reject);}));
  const loaded = loadWorkbookRuntime(source.snapshot().document(), {preparationScheduler}, () => {});
  source.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  return {runtime: loaded.runtime, releases, failures, preparationScheduler};
}

it("publishes one complete version after scheduled calculation and restores exact history", async () => {
  const {runtime, releases, preparationScheduler} = await fixture();
  const before = runtime.snapshot();
  let publications = 0;
  runtime.subscribe(() => publications++);
  const ticket = runtime.submit({kind: "workbook.recalculate", mode: "all"});
  await vi.waitFor(() => expect(releases.length).toBe(1));
  expect(runtime.snapshot()).toBe(before);
  expect(publications).toBe(0);
  expect(runtime.pendingCommandCount()).toBe(1);
  let settled = false;
  void ticket.result.then(() => {settled = true;});
  await vi.waitFor(() => {
    for (const release of releases.splice(0)) release();
    expect(settled).toBe(true);
  }, {timeout: 5000, interval: 1});
  const result = await ticket.result;
  expect(result.status).toBe("committed");
  expect(preparationScheduler.mock.calls.length).toBeGreaterThan(1);
  expect(preparationScheduler.mock.calls.every(args => args.length === 0)).toBe(true);
  expect(publications).toBe(1);
  expect(runtime.pendingCommandCount()).toBe(0);
  if (result.status !== "committed") throw new Error("Expected commit");
  expect(runtime.snapshot().cell("sheet-1", {row: 399, col: 0})?.value).toEqual({kind: "number", value: 400});
  const after = runtime.snapshot().document();
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.snapshot().document()).toEqual(after);
  runtime.dispose();
});

it("cancels a never-settling host pause and ignores its late completion", async () => {
  const {runtime, releases} = await fixture();
  const before = runtime.snapshot();
  const ticket = runtime.submit({kind: "workbook.recalculate", mode: "all"});
  await vi.waitFor(() => expect(releases.length).toBe(1));
  expect(ticket.cancel()).toBe(true);
  expect(await ticket.result).toMatchObject({status: "rejected", code: "canceled"});
  expect(runtime.pendingCommandCount()).toBe(0);
  expect(runtime.snapshot()).toBe(before);
  releases.shift()!();
  await Promise.resolve();
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "usable"}]})).status).toBe("committed");
  runtime.dispose();
});

it("rejects stale scheduled results after an independent authored command", async () => {
  const {runtime, releases} = await fixture();
  const ticket = runtime.submit({kind: "workbook.recalculate", mode: "all"});
  await vi.waitFor(() => expect(releases.length).toBe(1));
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "retained"}]})).status).toBe("committed");
  const current = runtime.snapshot();
  let settled = false;
  void ticket.result.then(() => {settled = true;});
  await vi.waitFor(() => {
    for (const release of releases.splice(0)) release();
    expect(settled).toBe(true);
  }, {timeout: 5000, interval: 1});
  expect(await ticket.result).toMatchObject({status: "rejected", code: "stale"});
  expect(runtime.snapshot()).toBe(current);
  runtime.dispose();
});

it("settles scheduler failure without publication and leaves later commands usable", async () => {
  const {runtime, failures} = await fixture();
  const before = runtime.snapshot();
  const result = runtime.execute({kind: "workbook.recalculate", mode: "all"});
  const failure = new Error("Host scheduling failed");
  const rejected = expect(result).rejects.toBe(failure);
  await vi.waitFor(() => expect(failures.length).toBe(1));
  failures[0](failure);
  await rejected;
  expect(runtime.pendingCommandCount()).toBe(0);
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 1, input: "recovered"}]})).status).toBe("committed");
  runtime.dispose();
});

it("continues synchronous checkpoints and still cancels an actual host pause", async () => {
  let resume!: () => void;
  const schedule = vi.fn<() => void | Promise<void>>()
    .mockReturnValueOnce(undefined)
    .mockReturnValueOnce(undefined)
    .mockImplementationOnce(() => new Promise<void>(resolve => {resume = resolve;}))
    .mockReturnValue(undefined);
  const runtime = createWorkbookRuntime({rows: 600, cols: 2, preparationScheduler: schedule}, () => {});
  try {
    const before = runtime.snapshot();
    const pending = runtime.submit({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 512}, (_, row) => ({row, col: 0, input: String(row + 1)})),
    });
    await vi.waitFor(() => expect(schedule).toHaveBeenCalledTimes(3));
    expect(runtime.snapshot()).toBe(before);
    expect(pending.cancel()).toBe(true);
    expect(await pending.result).toMatchObject({status: "rejected", code: "canceled"});
    resume();
    await Promise.resolve();
    expect(runtime.snapshot()).toBe(before);
    const committed = await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes:
      Array.from({length: 512}, (_, row) => ({row, col: 0, input: String(row + 1)})),
    });
    expect(committed.status).toBe("committed");
    expect(runtime.snapshot().cell("sheet-1", {row: 511, col: 0})?.value).toEqual({kind: "number", value: 512});
  } finally {runtime.dispose();}
});
