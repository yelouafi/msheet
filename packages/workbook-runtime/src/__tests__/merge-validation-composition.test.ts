import { expect, it } from "vitest";
import { createWorkbookRuntime, type SingleWorkbookCommand } from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 1, col: 1}};
const write = (row: number, col: number, input = "invalid"): SingleWorkbookCommand => ({kind: "cells.write", sheetId, writes: [{row, col, input}]});
const merge = (mode: "all" | "horizontal" | "vertical" = "all"): SingleWorkbookCommand => ({kind: "cells.merge", sheetId, range, mode, coveredContent: "discard"});
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [range], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject"}});
  return runtime;
}

it("does not validate writes explicitly discarded by a later merge, even if subsequently unmerged", async () => {
  for (const unmerge of [false, true]) {
    const runtime = await fixture();
    const commands: SingleWorkbookCommand[] = [write(1, 1), merge()];
    if (unmerge) commands.push({kind: "cells.unmerge", sheetId, range});
    expect((await runtime.execute({kind: "workbook.batch", commands})).status).toBe("committed");
    expect(runtime.snapshot().document().sheets[sheetId].cells).toEqual([]);
  }
});

it("retains validation for each mode's surviving anchors and for later writes", async () => {
  for (const [mode, row, col] of [["all", 0, 0], ["horizontal", 1, 0], ["vertical", 0, 1]] as const) {
    const runtime = await fixture(), before = runtime.snapshot();
    expect(await runtime.execute({kind: "workbook.batch", commands: [write(row, col), merge(mode)]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before);
    expect((await runtime.execute({kind: "workbook.batch", commands: [write(1, 1), merge(mode)]})).status).toBe("committed");
  }
  const runtime = await fixture();
  expect(await runtime.execute({kind: "workbook.batch", commands: [write(1, 1), merge(), {kind: "cells.unmerge", sheetId, range}, write(1, 1)]}))
    .toMatchObject({status: "rejected", code: "dataValidation"});
  expect((await runtime.execute({kind: "workbook.batch", commands: [write(1, 1), merge(), {kind: "cells.unmerge", sheetId, range}, write(1, 1, "TRUE")]})).status).toBe("committed");
});
