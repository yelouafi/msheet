import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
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
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = () => createWorkbookRuntime({rows: 30, cols: 12, formulaFunctionPacks: [aggregates]}, () => {});
async function edit(runtime: WorkbookRuntime, row: number, col: number, input: string) {
  await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
}
it("fills from every source edge and translates mixed formula references", async () => {
  const runtime = create();
  try {
    await edit(runtime, 0, 0, "1");
    await edit(runtime, 0, 1, "=A1+$A$1+A$1+$A1");
    const beforeFill = runtime.snapshot();
    await commit(runtime, {kind: "range.fill", sheetId, range: range(0, 1, 2, 1), options: {kind: "copy", direction: "down"}});
    const changed: string[] = [];
    for (let row = 0; row < 30; row++) for (let col = 0; col < 12; col++) {
      if (JSON.stringify(beforeFill.cell(sheetId, {row, col})) !== JSON.stringify(runtime.snapshot().cell(sheetId, {row, col}))) changed.push(`${row},${col}`);
    }
    expect(changed).toEqual(["1,1", "2,1"]);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("=A2+$A$1+A$1+$A2");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.input).toBe("=A3+$A$1+A$1+$A3");
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 1})?.input).toBe("=A1+$A$1+A$1+$A1");
    await edit(runtime, 4, 2, "Left");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(4, 0, 4, 2), options: {kind: "copy", direction: "left"}});
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.value).toBe("Left");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 1})?.value).toBe("Left");
    await edit(runtime, 7, 4, "Up");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(5, 4, 7, 4), options: {kind: "copy", direction: "up"}});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 4})?.value).toBe("Up");
    await edit(runtime, 9, 0, "Right");
    await commit(runtime, {kind: "range.fill", sheetId, range: range(9, 0, 9, 2), options: {kind: "copy", direction: "right"}});
    expect(runtime.snapshot().cell(sheetId, {row: 9, col: 2})?.value).toBe("Right");
  } finally {runtime.dispose();}
});
it("rejects fills intersecting merged ranges without writing hidden cells", async () => {
  const runtime = create();
  try {
    await edit(runtime, 0, 0, "Seed");
    await commit(runtime, {kind: "cells.merge", sheetId, range: range(1, 0, 2, 0), mode: "all", coveredContent: "reject"});
    const before = runtime.snapshot(), notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    try {
      expect(await runtime.execute({kind: "range.fill", sheetId, range: range(0, 0, 2, 0), options: {kind: "copy", direction: "down"}}))
        .toMatchObject({status: "rejected", code: "invalidRangeFill"});
      expect(runtime.snapshot()).toBe(before);
      expect(notify).not.toHaveBeenCalled();
    } finally {unsubscribe();}
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})).toBeUndefined();
    await commit(runtime, {kind: "cells.unmerge", sheetId, range: range(1, 0, 2, 0)});
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 0})?.value ?? null).toBeNull();
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 0})?.value ?? null).toBeNull();
  } finally {runtime.dispose();}
});
