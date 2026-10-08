import { expect, it } from "vitest";
import { createWorkbookRuntime } from "../index";
const write = (input: string, expectedRevision: number) => ({kind: "cells.write" as const, sheetId: "sheet-1", expectedRevision, writes: [{row: 0, col: 0, input}]});

it("checks captured revision at execution and publishes only the matching write", async () => {
  const runtime = createWorkbookRuntime({}, () => {}), events: unknown[] = [];
  runtime.subscribe(commit => events.push(commit));
  const first = runtime.execute(write("10", 0));
  const command = write("20", 0), second = runtime.execute(command);
  command.expectedRevision = 1;
  expect((await first).status).toBe("committed");
  expect(await second).toMatchObject({status: "rejected", code: "staleRevision"});
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})?.input).toBe("10");
  expect(events).toHaveLength(1);
});

it("rejects stale writes after history restores equal values and invalid revision guards", async () => {
  const runtime = createWorkbookRuntime({}, () => {});
  const edit = await runtime.execute(write("10", 0));
  if (edit.status !== "committed") throw new Error("Expected edit");
  await runtime.restore(edit.commit.history, "undo");
  expect(await runtime.execute(write("20", 0))).toMatchObject({status: "rejected", code: "staleRevision"});
  for (const revision of [-1, 0.5, NaN]) expect(await runtime.execute(write("20", revision))).toMatchObject({status: "rejected", code: "invalidRevision"});
  expect(runtime.snapshot().cell("sheet-1", {row: 0, col: 0})).toBeUndefined();
});
