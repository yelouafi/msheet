import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
const sheetId = "sheet-1", tableId = "table-1";
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 0, col: 0, input: "Item"}, {row: 0, col: 1, input: "Derived"},
    {row: 1, col: 0, input: "2"}, {row: 2, col: 0, input: "3"},
  ]});
  await runtime.execute({kind: "table.create", sheetId, name: "Sales", start: {row: 0, col: 0}, end: {row: 2, col: 1}});
  return runtime;
}
it("infers a filled formula column and extends its followers with one undoable commit", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=A2*2"}]});
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    const result = await runtime.execute({kind: "range.fill", sheetId,
      range: {start: {row: 1, col: 1}, end: {row: 4, col: 1}}, options: {kind: "copy", direction: "down"}});
    expect(result.status).toBe("committed"); expect(publications).toBe(1);
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: {end: {row: 4, col: 1}}, columns: [{name: "Item"}, {calculatedFormula: "=A2*2"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 6});
    if (result.status !== "committed") throw Error("Expected commit");
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().tables).toEqual(before.tables);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().tables[tableId].range.end.row).toBe(4);
  } finally {runtime.dispose();}
});
it("removes a calculated template when fill replaces its last formula with a literal", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=A2*2"});
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "literal"});
    expect((await runtime.execute({kind: "range.fill", sheetId,
      range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}, options: {kind: "copy", direction: "down"}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBeUndefined();
  } finally {runtime.dispose();}
});
it("grows only successful series targets and preserves typed values during calculated follower expansion", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.edit", sheetId, row: 1, col: 1, input: "=A2*2"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 2, col: 1, input: "10"}]});
    expect((await runtime.execute({kind: "range.fill", sheetId,
      range: {start: {row: 2, col: 1}, end: {row: 7, col: 1}}, options: {kind: "series", direction: "down", seriesType: "number", step: 1, stopValue: 12}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range.end).toEqual({row: 4, col: 1});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 1})?.value).toEqual({kind: "number", value: 11});
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 1})?.value).toEqual({kind: "number", value: 12});
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormulaOverrides).toMatchObject({2: true, 3: true, 4: true});
  } finally {runtime.dispose();}
});
it("infers from unchanged fill targets and preserves formatting while extending an autofill", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=A2*2"}, {row: 2, col: 1, input: "=A3*2"}]});
    expect((await runtime.execute({kind: "range.fill", sheetId,
      range: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}, options: {kind: "copy", direction: "down"}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBe("=A2*2");
    expect((await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 2, col: 1, format: {bold: true}}]})).status).toBe("committed");
    expect((await runtime.execute({kind: "range.autofill", sheetId,
      source: {start: {row: 2, col: 1}, end: {row: 2, col: 1}}, target: {row: 4, col: 1}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].range.end.row).toBe(4);
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 1})?.input).toBe("=A5*2");
    expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 4 && cell.col === 1)?.data.format).toMatchObject({bold: true});
  } finally {runtime.dispose();}
});
it("rejects the entire fill and growth when final batch validation rejects a filled value", async () => {
  const runtime = await fixture();
  try {
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    expect(await runtime.execute({kind: "workbook.batch", commands: [
      {kind: "range.fill", sheetId, range: {start: {row: 2, col: 0}, end: {row: 4, col: 0}}, options: {kind: "copy", direction: "down"}},
      {kind: "dataValidation.create", sheetId, definition: {
        ranges: [{start: {row: 3, col: 0}, end: {row: 3, col: 0}}], condition: {kind: "boolean"}, allowBlank: false, invalidBehavior: "reject",
      }},
    ]})).toMatchObject({status: "rejected", code: "dataValidation"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
  } finally {runtime.dispose();}
});
it("cancels a scheduled fill without exposing provisional table expansion", async () => {
  let armed = false, release!: () => void, reached!: () => void;
  const pause = new Promise<void>(resolve => {release = resolve;});
  const checkpoint = new Promise<void>(resolve => {reached = resolve;});
  const runtime = createWorkbookRuntime({rows: 500, cols: 4, preparationScheduler: async () => {
    if (armed) {reached(); await pause;}
  }}, () => {});
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 0, input: "=1"}]});
    await runtime.execute({kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 0}});
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    armed = true;
    const command = {kind: "range.fill" as const, sheetId, range: {start: {row: 1, col: 0}, end: {row: 399, col: 0}}, options: {kind: "copy" as const, direction: "down" as const}};
    const pending = runtime.execute(command);
    await checkpoint;
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    expect(runtime.cancelPendingCommands()).toBe(true);
    expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    armed = false; release();
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(publications).toBe(1);
    expect(runtime.snapshot().tables[tableId].range.end.row).toBe(399);
    expect(runtime.snapshot().tables[tableId].columns[0].calculatedFormula).toBe("=1");
  } finally {release(); runtime.dispose();}
});
it("chooses the final autofilled formula in fill order regardless of prior target occupancy", async () => {
  const runtime = await fixture();
  try {
    await runtime.execute({kind: "cells.write", sheetId, writes: [
      {row: 1, col: 1, input: "=A2*2"}, {row: 2, col: 1, input: "=A3*3"}, {row: 5, col: 1, input: "old"},
    ]});
    expect((await runtime.execute({kind: "range.autofill", sheetId,
      source: {start: {row: 1, col: 1}, end: {row: 2, col: 1}}, target: {row: 5, col: 1}})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[1].calculatedFormula).toBe("=A2*2");
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 1})?.value).toEqual({kind: "number", value: 6});
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 1})?.input).toBe("=A5*2");
  } finally {runtime.dispose();}
});
