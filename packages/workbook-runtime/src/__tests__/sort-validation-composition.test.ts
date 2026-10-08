import { expect, it } from "vitest";
import { createWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1";
const write = (row: number, input: string): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 0, input}]});
const sort = (order: "asc" | "desc"): SingleWorkbookCommand => ({kind: "range.sort", sheetId,
  range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, hasHeaders: false, keys: [{kind: "value", col: 0, order}]});
async function fixture(allRows: boolean, other: string) {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "workbook.batch", commands: [write(0, "2"), write(1, other)]});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 0, col: 0}, end: {row: allRows ? 1 : 0, col: 0}}],
    condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "literal", value: 8}}, allowBlank: false, invalidBehavior: "reject"}});
  return runtime;
}

it("follows written cells and their validation rules through the actual sort permutation", async () => {
  const runtime = await fixture(false, "5"), before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
  expect(await runtime.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc")]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 1, col: 0}]});
  expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
});

it("does not retroactively validate an untouched invalid cell sorted into the old write coordinate", async () => {
  const runtime = await fixture(true, "9");
  const outcome = await runtime.execute({kind: "workbook.batch", commands: [write(0, "6"), sort("desc")]});
  expect(outcome.status).toBe("committed");
  expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 1)?.data.content).toMatchObject({value: {value: 6}});
  expect(outcome).not.toHaveProperty("validation"); expect(outcome).not.toHaveProperty("validationSteps");
});

it("composes repeated sorts, later writes and merge discard without reconstructing plans", async () => {
  const runtime = await fixture(false, "5");
  expect(await runtime.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc"), sort("desc")]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 0}]});
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc"), write(1, "7")]})).status).toBe("committed");
  const second = await fixture(false, "5");
  expect((await second.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc"),
    {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, mode: "all", coveredContent: "discard"},
  ]})).status).toBe("committed");
});
