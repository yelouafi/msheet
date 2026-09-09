import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
// The replacement has no separate canInsertCells API. Validate the same semantic
// command against a detached reconstructed runtime to prove the dry-run outcome.
async function canApply(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {return (await loaded.runtime.execute(command)).status === "committed";} finally {loaded.runtime.dispose();}
}
it.each([
  {shift: "down", axis: "row", edge: {row: 4, col: 1}},
  {shift: "right", axis: "column", edge: {row: 1, col: 4}},
] as const)("rejects $shift when a durable edge cell would overflow, while allowing a blank edge", async ({axis, edge}) => {
  const runtime = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  const blank = createWorkbookRuntime({rows: 5, cols: 5}, () => {});
  try {
    await commit(runtime, {kind: "cells.edit", sheetId, ...edge, input: "valuable"});
    const command: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis, operation: "insert",
      range: {start: {row: 1, col: 1}, end: {row: 1, col: 1}}};
    const before = runtime.snapshot(), listener = vi.fn();
    runtime.subscribe(listener);
    expect(await canApply(runtime, command)).toBe(false);
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute(command)).status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(runtime.snapshot().revision).toBe(before.revision);
    expect(listener).not.toHaveBeenCalled();
    const blankBefore = blank.snapshot(), blankListener = vi.fn();
    blank.subscribe(blankListener);
    expect(await canApply(blank, command)).toBe(true);
    expect(blank.snapshot()).toBe(blankBefore);
    expect(blankListener).not.toHaveBeenCalled();
    await commit(blank, command);
  } finally {runtime.dispose(); blank.dispose();}
});
