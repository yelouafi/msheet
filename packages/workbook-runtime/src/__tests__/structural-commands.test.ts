import { DEFAULT_WORKSHEET_PROTECTION_PERMISSIONS as defaults } from "@msheet/core/protection";
import { expect, it } from "vitest";
import { createWorkbookRuntime, loadWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1";
const create = () => createWorkbookRuntime({rows: 10, cols: 10}, () => {});
const splice = (axis: "row" | "column", operation: "insert" | "delete", index: number, count = 1): SingleWorkbookCommand =>
  ({kind: "sheet.spliceAxis", sheetId, axis, operation, index, count});
const write = (row: number, col: number, input: string): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});

it.each(["row", "column"] as const)("publishes %s edits once with formula relocation, reload, and exact history", async axis => {
  const runtime = create();
  await runtime.execute({kind: "workbook.batch", commands: [write(2, 2, "7"), write(5, 5, "=C3*2")]});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  const result = await runtime.execute(splice(axis, "insert", 1, 2));
  expect(result.status).toBe("committed"); expect(publications).toBe(1);
  const after = runtime.snapshot(), formulaCell = axis === "row" ? {row: 7, col: 5} : {row: 5, col: 7};
  expect(after.cell(sheetId, formulaCell)?.value).toEqual({kind: "number", value: 14});
  const loaded = loadWorkbookRuntime(after.document(), {}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status === "loaded") expect(loaded.runtime.snapshot().cell(sheetId, formulaCell)?.value).toEqual({kind: "number", value: 14});
  if (result.status !== "committed") throw new Error("Expected commit");
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after.document());
});

it("validates earlier writes at structural destinations and rolls the whole batch back", async () => {
  const runtime = create();
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 2}, end: {row: 2, col: 2}}],
    condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [write(2, 2, "bad"), splice("row", "insert", 1)]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 3, col: 2}]});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(2, 2, "bad"), splice("row", "insert", 1), write(3, 2, "TRUE")]})).status)
    .toBe("committed");
  expect(publications).toBe(1);
});

it("does not revalidate existing invalid data and retires deleted explicit inputs", async () => {
  const runtime = create();
  await runtime.execute(write(2, 2, "bad"));
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 2, col: 2}, end: {row: 4, col: 2}}],
    condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  expect((await runtime.execute(splice("row", "insert", 1))).status).toBe("committed");
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(3, 2, "bad"), splice("row", "delete", 3)]})).status).toBe("committed");
});

it("rejects invalid splices atomically and keeps the queue usable", async () => {
  const runtime = create(), before = runtime.snapshot();
  for (const command of [splice("row", "delete", 0, 10), splice("column", "insert", -1), splice("row", "insert", 0, 0),
    {...splice("row", "insert", 0), axis: "other"} as unknown as SingleWorkbookCommand]) {
    expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "invalidStructuralEdit"});
    expect(runtime.snapshot()).toBe(before);
  }
  expect((await runtime.execute(splice("row", "delete", 0))).status).toBe("committed");
});

it("enforces structural source permissions through the public dispatcher", async () => {
  const runtime = create();
  expect((await runtime.execute({kind: "sheet.protect", sheetId, definition: {
    permissions: {...defaults, insertRows: true, deleteRows: true}, editableRanges: [
      {name: "Editable row", access: {kind: "open"}, ranges: [{start: {row: 2, col: 0}, end: {row: 2, col: 9}}]},
    ],
  }})).status).toBe("committed");
  const before = runtime.snapshot();
  expect(await runtime.execute(splice("column", "insert", 1))).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(await runtime.execute(splice("row", "delete", 1))).toMatchObject({status: "rejected", code: "worksheetProtected"});
  expect(runtime.snapshot()).toBe(before);
  expect((await runtime.execute(splice("row", "delete", 2))).status).toBe("committed");
  expect((await runtime.execute(splice("row", "insert", 1))).status).toBe("committed");
});
