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

it("validates an earlier write at its sorted destination with no rule", async () => {
  const runtime = await fixture(false, "5");
  const rules = runtime.snapshot().document().sheets[sheetId].dataValidationRules;
  const result = await runtime.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc")]});
  expect(result.status).toBe("committed");
  expect([0, 1].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([
    {kind: "number", value: 5}, {kind: "number", value: 10},
  ]);
  expect(runtime.snapshot().document().sheets[sheetId].dataValidationRules).toBe(rules);
  expect(result).not.toHaveProperty("validation");
});

it("rejects an earlier write valid where written but invalid at its sorted destination", async () => {
  const runtime = await fixture(false, "5"), before = runtime.snapshot();
  const result = await runtime.execute({kind: "workbook.batch", commands: [write(1, "10"), sort("desc")]});
  expect(result).toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 0, col: 0}]});
  expect(result.validation).toHaveLength(1);
  expect(runtime.snapshot()).toBe(before);
});

it("does not retroactively validate an untouched invalid cell sorted into the old write coordinate", async () => {
  const runtime = await fixture(true, "9");
  const outcome = await runtime.execute({kind: "workbook.batch", commands: [write(0, "6"), sort("desc")]});
  expect(outcome.status).toBe("committed");
  expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 1)?.data.content).toMatchObject({value: {value: 6}});
  expect(outcome).not.toHaveProperty("validation"); expect(outcome).not.toHaveProperty("validationSteps");
});

it("composes repeated sorts and later writes without reconstructing plans", async () => {
  const runtime = await fixture(false, "5");
  expect(await runtime.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc"), sort("desc")]}))
    .toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 0}]});
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc"), write(1, "7")]})).status).toBe("committed");
});

it("merge discard retires a sorted pending write even when the destination rejects blanks", async () => {
  const second = await fixture(true, "5"), before = second.snapshot();
  const rejected = await second.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc")]});
  expect(rejected).toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 1, col: 0}]});
  expect(rejected.validation).toHaveLength(1);
  expect(second.snapshot()).toBe(before);
  const rules = before.document().sheets[sheetId].dataValidationRules;
  expect(rules).toHaveLength(1);
  expect(rules![0].allowBlank).toBe(false);
  expect((await second.execute({kind: "workbook.batch", commands: [write(0, "10"), sort("asc"),
    {kind: "cells.merge", sheetId, range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, mode: "all", coveredContent: "discard"},
  ]})).status).toBe("committed");
  expect([0, 1].map(row => second.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual([{kind: "number", value: 5}, undefined]);
  expect(second.snapshot().document().sheets[sheetId].dataValidationRules).toBe(rules);
  expect(Object.values(second.snapshot().document().sheets[sheetId].merges)).toEqual([{start: {row: 0, col: 0}, end: {row: 1, col: 0}}]);
});

it("table sort rejects a write valid where written but invalid at its final body coordinate", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  try {
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["Header", "2", "5"].map((input, row) => ({row, col: 0, input}))})).status).toBe("committed");
    expect((await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}, name: "Items"})).status).toBe("committed");
    expect((await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 0}, end: {row: 1, col: 0}}],
      condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "literal", value: 8}}, allowBlank: false, invalidBehavior: "reject"}})).status).toBe("committed");
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "workbook.batch", commands: [write(2, "10"),
      {kind: "table.sort", tableId: "table-1", keys: [{kind: "value", col: 0, order: "desc"}]},
    ]});
    expect(result).toMatchObject({status: "rejected", code: "dataValidation", validation: [{sheetId, row: 1, col: 0}]});
    expect(result.validation).toHaveLength(1);
    expect(runtime.snapshot()).toBe(before);
    expect([0, 1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual(["Header", {kind: "number", value: 2}, {kind: "number", value: 5}]);
  } finally {runtime.dispose();}
});
