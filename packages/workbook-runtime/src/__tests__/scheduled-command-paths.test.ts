import {expect, it} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";

const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 399, col: 0}};
const cases: {command: WorkbookCommand; expected: number; col?: number}[] = [
  {command: {kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range, targetStart: {row: 0, col: 2}}, col: 2, expected: 400},
  {command: {kind: "range.fill", sheetId, range, options: {kind: "copy", direction: "down"}}, expected: 1},
  {command: {kind: "range.sort", sheetId, range: {...range, end: {row: 399, col: 1}}, hasHeaders: false,
    keys: [{kind: "value", col: 1, order: "asc"}]}, expected: 1},
  {command: {kind: "name.rename", name: "Rate", newName: "NewRate"}, expected: 400},
  {command: {kind: "sheet.duplicate", sheetId, beforeSheetId: null}, expected: 400},
  {command: {kind: "sheet.delete", sheetId: "sheet-2"}, expected: 400},
];

it.each(cases)("schedules $command.kind with one publication and exact reload/history", async ({command, expected, col = 0}) => {
  const source = createWorkbookRuntime({rows: 500, cols: 8}, () => {});
  await source.execute({kind: "sheet.create", name: "Other"});
  await source.execute({kind: "name.setFormula", name: "Rate", sheetId, baseCell: range.start, refersTo: "=1"});
  expect((await source.execute({kind: "cells.write", sheetId, writes: Array.from({length: 400}, (_, row) => [
    {row, col: 0, input: `=Rate+${row}`}, {row, col: 1, input: String(400 - row)},
  ]).flat()})).status).toBe("committed");
  let pauses = 0, publications = 0;
  let before: ReturnType<typeof source.snapshot>;
  const loaded = loadWorkbookRuntime(source.snapshot().document(), {preparationScheduler: async () => {
    pauses++;
    expect(runtime.snapshot()).toBe(before);
    expect(publications).toBe(0);
  }}, () => {});
  source.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime;
  before = runtime.snapshot();
  const unsubscribe = runtime.subscribe(() => publications++);
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  expect(pauses).toBeGreaterThan(0);
  expect(publications).toBe(1);
  unsubscribe();
  expect(runtime.snapshot().cell(sheetId, {row: 399, col})?.value).toEqual({kind: "number", value: expected});
  const after = runtime.snapshot().document();
  if (result.status !== "committed") throw new Error("Expected scheduled commit");
  await runtime.restore(result.commit.history, "undo");
  expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo");
  expect(runtime.snapshot().document()).toEqual(after);
  const reloaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {}, () => {});
  if (reloaded.status !== "loaded") throw new Error(reloaded.message);
  expect(reloaded.runtime.snapshot().document()).toEqual(after);
  reloaded.runtime.dispose(); runtime.dispose();
});

it("discards a scheduled copy when a later batch rule rejects its final writes", async () => {
  const source = createWorkbookRuntime({rows: 500, cols: 8}, () => {});
  await source.execute({kind: "cells.write", sheetId, writes: Array.from({length: 400}, (_, row) => ({row, col: 0, input: "=1"}))});
  let pauses = 0;
  const loaded = loadWorkbookRuntime(source.snapshot().document(), {preparationScheduler: async () => {pauses++;}}, () => {});
  source.dispose();
  if (loaded.status !== "loaded") throw new Error(loaded.message);
  const runtime = loaded.runtime, before = runtime.snapshot();
  let publications = 0;
  runtime.subscribe(() => publications++);
  const result = await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "range.copy", sourceSheetId: sheetId, targetSheetId: sheetId, sourceRange: range, targetStart: {row: 0, col: 2}},
    {kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 2}, end: {row: 399, col: 2}}],
      allowBlank: false, invalidBehavior: "reject", condition: {kind: "boolean"}}},
  ]});
  expect(result).toMatchObject({status: "rejected", code: "dataValidation"});
  expect(pauses).toBeGreaterThan(0);
  expect(publications).toBe(0);
  expect(runtime.snapshot()).toBe(before);
  expect(runtime.pendingCommandCount()).toBe(0);
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 1, input: "usable"}]})).status).toBe("committed");
  runtime.dispose();
});
