import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1";
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const shift = (axis: "row" | "column", operation: "insert" | "delete", selected = range(1, 1)): SingleWorkbookCommand =>
  ({kind: "range.shiftCells", sheetId, axis, operation, range: selected});

it.each(["row", "column"] as const)("publishes one fixed-grid %s shift with exact history, effects and reload", async axis => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const source = axis === "row" ? {row: 2, col: 1} : {row: 1, col: 2};
  await runtime.execute({kind: "cells.write", sheetId, writes: [{...source, input: "7"}, {row: 0, col: 0, input: axis === "row" ? "=B3*2" : "=C2*2"}]});
  const before = runtime.snapshot().document(); let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute(shift(axis, "insert"));
  expect(result.status).toBe("committed"); if (result.status !== "committed") throw new Error(JSON.stringify(result));
  const after = runtime.snapshot().document(), destination = {...source, [axis === "row" ? "row" : "col"]: 3};
  expect(runtime.snapshot().cell(sheetId, destination)?.value).toEqual({kind: "number", value: 7});
  expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toEqual({kind: "number", value: 14});
  expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 10, columns: 10});
  expect(result.commit.structure).toEqual([{sheetId, axis, operation: "insert", index: 1, count: 1, lane: {start: 1, end: 1}}]);
  expect(publications).toBe(1);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  const loaded = loadWorkbookRuntime(after, {}, () => {}); if (loaded.status !== "loaded") throw new Error(JSON.stringify(loaded));
  expect((await loaded.runtime.execute(shift(axis, "delete"))).status).toBe("committed");
  expect(loaded.runtime.snapshot().cell(sheetId, source)?.value).toEqual({kind: "number", value: 7});
});

it("validates only surviving explicit inputs in the correct lane after an ordered batch", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range(0, 0, 9, 9)],
    condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  const write = (row: number, col: number): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col, input: "bad"}]});
  const deletion = shift("row", "delete", range(2, 1));
  const before = runtime.snapshot();
  const moved = await runtime.execute({kind: "workbook.batch", commands: [write(3, 1), deletion]});
  expect(moved).toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 2, col: 1}]});
  expect(runtime.snapshot()).toBe(before);
  const outside = await runtime.execute({kind: "workbook.batch", commands: [write(2, 0), deletion]});
  expect(outside).toMatchObject({status: "rejected", validation: [{row: 2, col: 0}]});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(2, 1), deletion]})).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})).toBeUndefined();
});

it("supports complete-lane deletion and rejects invalid or overflowing edits atomically", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 9, col: 1, input: "keep"}, {row: 9, col: 0, input: "outside"}]});
  const before = runtime.snapshot();
  expect((await runtime.execute(shift("row", "insert"))).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(shift("row", "delete", range(0, 10)))).status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(shift("row", "delete", range(0, 1, 9, 1)))).status).toBe("committed");
  expect(runtime.snapshot().cell(sheetId, {row: 9, col: 0})?.value).toBe("outside");
  expect(runtime.snapshot().cell(sheetId, {row: 9, col: 1})).toBeUndefined();
  expect(runtime.snapshot().sheet(sheetId)).toMatchObject({rows: 10, columns: 10});
});
