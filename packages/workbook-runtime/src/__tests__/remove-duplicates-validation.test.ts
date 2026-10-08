import {expect, it} from "vitest";
import {createWorkbookRuntime, type SingleWorkbookCommand} from "../index";
const sheetId = "sheet-1";
const remove: SingleWorkbookCommand = {kind: "range.removeDuplicates", sheetId,
  range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, hasHeaders: false, columnIndexes: [0]};
const write = (row: number, input: string): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col: 1, input}]});
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 5}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "a"}, {row: 1, col: 0, input: "a"}, {row: 2, col: 0, input: "b"},
    {row: 0, col: 1, input: "2"}, {row: 1, col: 1, input: "2"}, {row: 2, col: 1, input: "3"},
  ]});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [{start: {row: 1, col: 1}, end: {row: 1, col: 1}}],
    condition: {kind: "number", mode: "decimal", operator: "lessThan", operand: {kind: "literal", value: 8}}, allowBlank: false, invalidBehavior: "reject"}});
  return runtime;
}
it("validates surviving explicit writes at their compacted coordinates against anchored rules", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot();
    const outcome = await runtime.execute({kind: "workbook.batch", commands: [write(2, "10"), remove]});
    expect(outcome).toMatchObject({status: "rejected", code: "dataValidation", validation: [{row: 1, col: 1}]});
    expect(outcome.duplicateRemovals).toBeUndefined(); expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
});
it("retires removed-row writes and validates only a later replacement at the retained destination", async () => {
  const runtime = await fixture();
  try {
    expect((await runtime.execute({kind: "workbook.batch", commands: [write(1, "10"), remove]})).status).toBe("committed");
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("3");
  } finally {runtime.dispose();}
  const other = await fixture();
  try {
    expect((await other.execute({kind: "workbook.batch", commands: [write(2, "10"), remove, write(1, "7")]})).status).toBe("committed");
    expect(other.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("7");
  } finally {other.dispose();}
});
it("keeps coordinate-owned rules anchored without treating retained preexisting values as fresh input", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute(write(2, "10"));
    const rules = runtime.snapshot().sheet(sheetId).dataValidationRules;
    expect((await runtime.execute(remove)).status).toBe("committed");
    expect(runtime.snapshot().sheet(sheetId).dataValidationRules).toEqual(rules);
    expect(runtime.snapshot().cell(sheetId, {row: 1, col: 1})?.input).toBe("10");
  } finally {runtime.dispose();}
});
