import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1";
const range = (row: number, col: number) => ({start: {row, col}, end: {row, col}});
const move = {kind: "range.move", sourceSheetId: sheetId, sourceRange: range(0, 0), targetSheetId: sheetId,
  targetStart: {row: 4, col: 4}, targetPlacement: {kind: "insertCells", shift: "down"}} as const;
const write = (row: number, col: number, input: string): Extract<WorkbookCommand, {kind: "cells.write"}> => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});
const validation = (row: number, col: number): WorkbookCommand => ({kind: "dataValidation.create", sheetId,
  definition: {ranges: [range(row, col)], allowBlank: false, invalidBehavior: "reject",
    condition: {kind: "list", source: {kind: "literal", values: ["Allowed"]}}}});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result;
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await commit(runtime, {kind: "workbook.batch", commands: [write(0, 0, "source"), write(4, 4, "lane")]});
  return runtime;
}
it("publishes one complete insert-and-move transition with structural effects and exact history", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot(), notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    const result = await commit(runtime, move);
    unsubscribe();
    expect(notify).toHaveBeenCalledTimes(1);
    expect(notify.mock.calls[0][0].before).toBe(before);
    expect(notify.mock.calls[0][0].after).toBe(runtime.snapshot());
    expect(result.commit.structure).toEqual([{sheetId, axis: "row", operation: "insert", index: 4, count: 1, lane: {start: 4, end: 4}}]);
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 4})?.input).toBe("source");
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 4})?.input).toBe("lane");
    const after = runtime.snapshot();
    expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
    expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
it.each(["moved input", "prior shifted write", "later batch member"] as const)("rolls back the insertion when final validation rejects %s", async scenario => {
  const runtime = await fixture();
  try {
    let command: WorkbookCommand;
    if (scenario === "moved input") {
      await commit(runtime, validation(0, 0));
      command = move;
    } else if (scenario === "prior shifted write") {
      await commit(runtime, write(4, 4, "Allowed"));
      await commit(runtime, validation(4, 4));
      command = {kind: "workbook.batch", commands: [write(4, 4, "bad"), move]};
    } else {
      await commit(runtime, validation(8, 8));
      command = {kind: "workbook.batch", commands: [move, write(8, 8, "bad")]};
    }
    const before = runtime.snapshot(), notify = vi.fn(), unsubscribe = runtime.subscribe(notify);
    try {
      const result = await runtime.execute(command);
      expect(result).toMatchObject({status: "rejected", code: "dataValidation"});
      expect(result.validation).toHaveLength(1);
      expect(result.validation?.[0]).toMatchObject({sheetId, row: scenario === "moved input" ? 4 : scenario === "prior shifted write" ? 5 : 8,
        col: scenario === "later batch member" ? 8 : 4});
      expect(runtime.snapshot()).toBe(before);
      expect(notify).not.toHaveBeenCalled();
    } finally {unsubscribe();}
  } finally {runtime.dispose();}
});
