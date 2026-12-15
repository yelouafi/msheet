import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS as fullPreset} from "@msheet/formula-packs-full-preset";
import {ErrorType} from "@msheet/core/errors";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";
const sheetId = "sheet-1", pivotId = "pivot-1", region = "sales-source:field:1", sales = "sales-source:field:2", currency = '"$"#,##0.00';
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const outcome = await runtime.execute(command); expect(outcome.status, JSON.stringify(outcome)).toBe("committed"); if (outcome.status !== "committed") throw Error("Expected commit"); return outcome;
}
async function fixture() {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10, formulaFunctionPacks: fullPreset}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [["Region", "Sales"], ["North", "10"], ["South", "20"]].flatMap((row, r) => row.map((input, col) => ({row: r, col, input})))}); return runtime;
}
const create = (col = 0, formatted = true): WorkbookCommand => ({kind: "pivot.create", name: "Sales Pivot", sheetId, anchor: {row: 5, col}, source: {kind: "range", sheetId, range: {start: {row: 0, col: 0}, end: {row: 2, col: 1}}, fieldIds: [region, sales]},
  definition: {rowFieldIds: [region], columnFieldIds: [], filters: [], measures: [{id: "sales-sum", sourceFieldId: sales, caption: "Sum of Sales", summarizeBy: "sum", ...(formatted ? {displayFormat: currency} : {})}]}});
function reload(runtime: WorkbookRuntime) {
  const saved = JSON.parse(JSON.stringify(runtime.snapshot().document())), loaded = loadWorkbookRuntime(saved, {formulaFunctionPacks: fullPreset}, () => {}); expect(loaded.status).toBe("loaded"); if (loaded.status === "loaded") {try {expect(loaded.runtime.snapshot().document()).toEqual(saved);} finally {loaded.runtime.dispose();}}
}
it("invalidates the original generated-cell formula readers after refresh, movement and deletion", async () => {
  const runtime = await fixture(); const value = (row: number, col: number) => runtime.snapshot().cell(sheetId, {row, col})?.value;
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 10, col: 0, input: "=SUM(B7:B9)"}, {row: 20, col: 0, input: "=B16"}]}); await commit(runtime, create());
    expect(value(5, 0)).toBe("Region"); expect(value(5, 1)).toBe("Sum of Sales"); expect(value(6, 0)).toBe("North"); expect(value(6, 1)).toEqual({kind: "number", value: 10});
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 1})?.format?.displayFormat).toBe(currency);
    expect(value(8, 1)).toEqual({kind: "number", value: 30}); expect(value(10, 0)).toEqual({kind: "number", value: 60}); expect(value(20, 0)).toEqual({kind: "number", value: 0});
    expect(runtime.snapshot().document().sheets[sheetId].cells.some(cell => cell.row === 6 && cell.col === 1)).toBe(false);
    await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "15"}]}); expect(value(10, 0)).toEqual({kind: "number", value: 60});
    await commit(runtime, {kind: "pivot.refresh", pivotIds: [pivotId]}); expect(value(8, 1)).toEqual({kind: "number", value: 35}); expect(value(10, 0)).toEqual({kind: "number", value: 70});
    expect(runtime.snapshot().cell(sheetId, {row: 8, col: 1})?.format?.displayFormat).toBe(currency); reload(runtime);
    const before = runtime.snapshot(), moved = await commit(runtime, {kind: "pivot.setPlacements", updates: [{pivotId, sheetId, anchor: {row: 12, col: 0}}]}), after = runtime.snapshot();
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})).toBeUndefined(); expect(value(10, 0)).toEqual({kind: "number", value: 0}); expect(value(15, 1)).toEqual({kind: "number", value: 35}); expect(value(20, 0)).toEqual({kind: "number", value: 35}); reload(runtime);
    expect((await runtime.restore(moved.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(moved.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
    await commit(runtime, {kind: "pivot.delete", pivotIds: [pivotId]}); expect(runtime.snapshot().cell(sheetId, {row: 12, col: 0})).toBeUndefined(); expect(value(20, 0)).toEqual({kind: "number", value: 0}); reload(runtime);
  } finally {runtime.dispose();}
});
it("rejects original direct, mixed bulk, clear and formatting writes into generated cells atomically", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, {kind: "cells.format", sheetId, writes: [{row: 6, col: 1, format: {bold: true}}]}); await commit(runtime, create());
    const reject = async (command: WorkbookCommand) => {const before = runtime.snapshot(); expect(await runtime.execute(command)).toMatchObject({status: "rejected", code: "pivotResultCell"}); expect(runtime.snapshot()).toBe(before);};
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 1})).toMatchObject({value: {kind: "number", value: 10}, format: {bold: true, displayFormat: currency}});
    await reject({kind: "cells.write", sheetId, writes: [{row: 6, col: 1, input: "999"}]});
    await reject({kind: "workbook.batch", commands: [{kind: "cells.write", sheetId, writes: [{row: 10, col: 2, input: "must not commit"}]}, {kind: "cells.clearAll", sheetId, ranges: [{start: {row: 7, col: 1}, end: {row: 7, col: 1}}]}]});
    expect(runtime.snapshot().cell(sheetId, {row: 10, col: 2})).toBeUndefined(); expect(runtime.snapshot().cell(sheetId, {row: 7, col: 1})?.value).toEqual({kind: "number", value: 20});
    await reject({kind: "cells.clearContent", sheetId, ranges: [{start: {row: 5, col: 0}, end: {row: 5, col: 0}}]});
    await reject({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 6, col: 1}, end: {row: 6, col: 1}}], format: {italic: true}});
    await reject({kind: "cells.format", sheetId, writes: [{row: 6, col: 1, format: {underline: true}}]});
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 1})?.format).toEqual({bold: true, displayFormat: currency});
    expect(runtime.snapshot().document().sheets[sheetId].cells.find(cell => cell.row === 6 && cell.col === 1)?.data).toEqual({content: {kind: "literal", input: "", value: null}, format: {bold: true}}); reload(runtime);
  } finally {runtime.dispose();}
});
it("blocks the original dynamic array at a generated Pivot boundary without overwriting its cells", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, create(3, false)); await commit(runtime, {kind: "cells.write", sheetId, writes: [{row: 6, col: 0, input: "=SEQUENCE(1,5)"}]});
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 0})?.value).toMatchObject({kind: "error", type: ErrorType.SPILL}); expect(runtime.snapshot().cell(sheetId, {row: 6, col: 0})?.spill).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 3})?.value).toBe("North"); expect(runtime.snapshot().cell(sheetId, {row: 6, col: 4})?.value).toEqual({kind: "number", value: 10}); reload(runtime);
    await commit(runtime, {kind: "pivot.delete", pivotIds: [pivotId]});
    expect(runtime.snapshot().cells(sheetId, {start: {row: 6, col: 0}, end: {row: 6, col: 4}}).map(entry => entry.cell.value)).toEqual([1, 2, 3, 4, 5].map(value => ({kind: "number", value}))); reload(runtime);
  } finally {runtime.dispose();}
});
it("keeps the original adjacent edit while suppressing table expansion into a Pivot", async () => {
  const runtime = await fixture();
  try {
    await commit(runtime, create(0, false));
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 3, col: 0}, end: {row: 4, col: 2}, hasHeaders: true});
    const before = runtime.snapshot(), edited = await commit(runtime, {kind: "cells.edit", sheetId, row: 5, col: 2, input: "standalone"}), after = runtime.snapshot();
    expect(after.cell(sheetId, {row: 5, col: 2})?.value).toBe("standalone");
    expect(after.tables["table-1"].range).toEqual({start: {row: 3, col: 0}, end: {row: 4, col: 2}});
    expect(after.cell(sheetId, {row: 5, col: 0})?.value).toBe("Region"); expect(after.cell(sheetId, {row: 5, col: 1})?.value).toBe("Sum of Sales"); reload(runtime);
    expect((await runtime.restore(edited.commit.history, "undo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(before.document());
    expect((await runtime.restore(edited.commit.history, "redo")).status).toBe("committed"); expect(runtime.snapshot().document()).toEqual(after.document());
  } finally {runtime.dispose();}
});
