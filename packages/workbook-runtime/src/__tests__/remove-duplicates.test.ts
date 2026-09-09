import {expect, it} from "vitest";
import {createWorkbookRuntime, type SingleWorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
const sheetId = "sheet-1", tableId = "table-1";
const range = (row: number, col = 2) => ({start: {row: 0, col: 0}, end: {row, col}});
const setup = () => createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
async function write(runtime: ReturnType<typeof setup>, rows: string[][]) {
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: rows.flatMap((cells, row) => cells.map((input, col) => ({row, col, input})))})).status).toBe("committed");
}
it("compacts ordinary rows with translated formulas and cell formatting while retaining outside cells and exact history", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["Product", "Qty", "Total"], ["Tea", "2", "=B2*10"], ["Coffee", "3", "=B3*10"], ["tea", "2", "=B4*100"], ["Mint", "4", "=B5*2"]]);
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 4, input: "outside"}]});
    await runtime.execute({kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 4, col: 0}, end: {row: 4, col: 0}}], format: {bold: true}});
    const before = runtime.snapshot();
    const command = {kind: "range.removeDuplicates", sheetId, range: range(4), hasHeaders: true, columnIndexes: [0, 1]} as const;
    const result = await runtime.execute(command);
    expect(result.status).toBe("committed");
    expect(result.duplicateRemovals).toEqual([{sheetId, range: range(3), removedRowCount: 1, uniqueRowCount: 3}]);
    expect([0, 1, 2].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.input)).toEqual(["Product", "Tea", "Coffee"]);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})).toMatchObject({input: "Mint", format: {bold: true}});
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 2})).toMatchObject({input: "=B4*2", value: {kind: "number", value: 8}});
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 4})?.input).toBe("outside");
    expect(before.cell(sheetId, {row: 3, col: 0})?.input).toBe("tea");
    if (result.status !== "committed") throw Error("Expected commit");
    const after = runtime.snapshot().document();
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before.document());
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
    const unchanged = await runtime.execute({...command, range: range(3)});
    expect(unchanged.status).toBe("unchanged"); expect(unchanged.duplicateRemovals?.[0]).toMatchObject({removedRowCount: 0, uniqueRowCount: 3});
    expect(Object.isFrozen(result.duplicateRemovals?.[0].range.end)).toBe(true);
  } finally {runtime.dispose();}
});
it("shrinks a table and recreates filtered totals after stable case-insensitive duplicate removal", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["Product", "Qty", "Price"], ["Tea", "2", "5"], ["Coffee", "3", "7"], ["tea", "2", "9"], ["Mint", "4", "11"]]);
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 4, input: "outside"}]});
    await runtime.execute({kind: "table.create", sheetId, name: "SalesData", ...range(4)});
    await runtime.execute({kind: "table.setTotalsVisible", tableId, visible: true});
    await runtime.execute({kind: "table.setColumnTotal", tableId, columnId: runtime.snapshot().tables[tableId].columns[2].id, total: {kind: "aggregate", function: "sum"}});
    await runtime.execute({kind: "filter.set", target: {kind: "table", sheetId, tableId}, criteria: {1: {type: "greaterThanOrEqual", value: 3}}});
    const result = await runtime.execute({kind: "table.removeDuplicates", tableId, columnIndexes: [0, 1]});
    expect(result.status).toBe("committed");
    expect(result.duplicateRemovals?.[0]).toEqual({sheetId, tableId, range: range(4), removedRowCount: 1, uniqueRowCount: 3});
    expect(runtime.snapshot().tables[tableId]).toMatchObject({range: range(4), showTotals: true});
    expect([1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.input)).toEqual(["Tea", "Coffee", "Mint"]);
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 2})?.input).toBe("11");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 0})?.input).toBe("Total");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 0})?.input).toBe("Mint");
    expect(runtime.snapshot().cell(sheetId, {row: 4, col: 2})).toMatchObject({input: "=SUBTOTAL(109,SalesData[Price])", value: {kind: "number", value: 18}});
    expect(runtime.snapshot().document().results.filteredRows[sheetId]).toEqual({1: true});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})).toBeUndefined();
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 4})?.input).toBe("outside");
    const repeated = await runtime.execute({kind: "table.removeDuplicates", tableId, columnIndexes: [0, 1]});
    expect(repeated.status).toBe("unchanged"); expect(repeated.duplicateRemovals?.[0]).toMatchObject({removedRowCount: 0, uniqueRowCount: 3});
  } finally {runtime.dispose();}
});
it("compares settled formula values and separates numeric boolean and text values while merging empty text with blanks", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["1"], ["'1"], ["TRUE"], ["'TRUE"], ["=1"], ["=TRUE"], [""], ['=""'], ["'true"]]);
    const result = await runtime.execute({kind: "range.removeDuplicates", sheetId, range: range(8, 0), hasHeaders: false, columnIndexes: [-1, 0, 0, 5, 0.5]});
    expect(result.status).toBe("committed");
    expect(result.duplicateRemovals?.[0]).toMatchObject({removedRowCount: 4, uniqueRowCount: 5});
    expect([0, 1, 2, 3].map(row => runtime.snapshot().cell(sheetId, {row, col: 0})?.input)).toEqual(["1", "'1", "TRUE", "'TRUE"]);
  } finally {runtime.dispose();}
});
it("projects calculated overrides onto retained table rows and recomputes follower formulas", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["Key", "Qty", "Amount"], ["a", "2"], ["a", "7"], ["b", "3"], ["c", "4"]]);
    await runtime.execute({kind: "table.create", sheetId, name: "SalesData", ...range(4)});
    const columnId = runtime.snapshot().tables[tableId].columns[2].id;
    await runtime.execute({kind: "table.setColumnFormula", tableId, columnId, formula: "=B2*10", overridePolicy: "replace"});
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 3, col: 2, input: "99"}]});
    expect((await runtime.execute({kind: "table.removeDuplicates", tableId, columnIndexes: [0]})).status).toBe("committed");
    expect(runtime.snapshot().tables[tableId].columns[2].calculatedFormulaOverrides).toEqual({2: true});
    expect(runtime.snapshot().cell(sheetId, {row: 2, col: 2})?.input).toBe("99");
    expect(runtime.snapshot().cell(sheetId, {row: 3, col: 2})).toMatchObject({input: "=B4*10", value: {kind: "number", value: 40}});
  } finally {runtime.dispose();}
});
it("rejects ordinary table overlap and merged headers atomically and suppresses earlier receipts when a batch fails", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["a", "a"], ["a", "a"], ["a", "a"]]);
    const remove = {kind: "range.removeDuplicates", sheetId, range: range(2, 1), hasHeaders: false, columnIndexes: [0]} as const;
    const before = runtime.snapshot().document();
    const failed = await runtime.execute({kind: "workbook.batch", commands: [remove, {...remove, columnIndexes: []}]});
    expect(failed.status).toBe("rejected"); expect(failed.duplicateRemovals).toBeUndefined();
    expect(runtime.snapshot().document()).toEqual(before);
    await runtime.execute({kind: "cells.merge", sheetId, range: range(0, 1), mode: "all", coveredContent: "discard"});
    expect((await runtime.execute({...remove, hasHeaders: true})).status).toBe("rejected");
  } finally {runtime.dispose();}
  const second = setup();
  try {
    await write(second, [["Key"], ["a"], ["a"]]);
    await second.execute({kind: "table.create", sheetId, name: "Data", ...range(2, 0)});
    const before = second.snapshot().document();
    expect((await second.execute({kind: "range.removeDuplicates", sheetId, range: range(2, 0), hasHeaders: true, columnIndexes: [0]})).status).toBe("rejected");
    expect(second.snapshot().document()).toEqual(before);
  } finally {second.dispose();}
});
it("returns ordered receipts for committed and unchanged operations within one atomic batch", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["a"], ["a"], ["b"]]);
    const commands: SingleWorkbookCommand[] = [
      {kind: "range.removeDuplicates", sheetId, range: range(2, 0), hasHeaders: false, columnIndexes: [0]},
      {kind: "range.removeDuplicates", sheetId, range: range(1, 0), hasHeaders: false, columnIndexes: [0]},
    ];
    const result = await runtime.execute({kind: "workbook.batch", commands});
    expect(result.status).toBe("committed");
    expect(result.duplicateRemovals?.map(item => [item.removedRowCount, item.uniqueRowCount])).toEqual([[1, 2], [0, 2]]);
  } finally {runtime.dispose();}
});
it("cancels a scheduled compaction without publishing cells or receipts", async () => {
  let armed = false, release!: () => void, reached!: () => void;
  const pause = new Promise<void>(resolve => {release = resolve;});
  const checkpoint = new Promise<void>(resolve => {reached = resolve;});
  const runtime = createWorkbookRuntime({rows: 500, cols: 4, preparationScheduler: async () => {if (armed) {reached(); await pause;}}}, () => {});
  try {
    await write(runtime, Array.from({length: 300}, (_, row) => [String(row % 3)]));
    const before = runtime.snapshot(); let publications = 0; runtime.subscribe(() => publications++);
    armed = true;
    const command = {kind: "range.removeDuplicates" as const, sheetId, range: range(299, 0), hasHeaders: false, columnIndexes: [0]};
    const pending = runtime.execute(command);
    await checkpoint;
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    expect(runtime.cancelPendingCommands()).toBe(true);
    expect(await pending).toMatchObject({status: "rejected", code: "canceled"});
    expect(runtime.snapshot()).toBe(before); expect(publications).toBe(0);
    armed = false; release();
    expect((await runtime.execute(command)).duplicateRemovals?.[0]).toMatchObject({removedRowCount: 297, uniqueRowCount: 3});
    expect(publications).toBe(1);
  } finally {release(); runtime.dispose();}
});
it("rejects spills including a follower-only source, and bounds comparisons with the command budget", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["=SEQUENCE(4)"]]);
    const before = runtime.snapshot();
    const result = await runtime.execute({kind: "range.removeDuplicates", sheetId, range: {start: {row: 1, col: 0}, end: {row: 3, col: 0}}, hasHeaders: false, columnIndexes: [0]});
    expect(result.status).toBe("rejected"); expect(runtime.snapshot()).toBe(before);
  } finally {runtime.dispose();}
  const limited = createWorkbookRuntime({rows: 1000, cols: 2, calculationLimits: {maxCellReads: 200}}, () => {});
  try {
    const before = limited.snapshot();
    const result = await limited.execute({kind: "range.removeDuplicates", sheetId, range: range(999, 0), hasHeaders: false, columnIndexes: [0]});
    expect(result).toMatchObject({status: "rejected", code: "calculationLimit"}); expect(result.duplicateRemovals).toBeUndefined(); expect(limited.snapshot()).toBe(before);
  } finally {limited.dispose();}
});
it("publishes immutable duplicate receipts with the commit and omits them from undo and redo", async () => {
  const runtime = setup();
  try {
    await write(runtime, [["a"], ["a"]]);
    const events: import("../index").WorkbookCommit[] = [];
    runtime.subscribe(commit => events.push(commit));
    const result = await runtime.execute({kind: "range.removeDuplicates", sheetId, range: range(1, 0), hasHeaders: false, columnIndexes: [0]});
    if (result.status !== "committed") throw Error("Expected commit");
    expect(events[0]).toBe(result.commit); expect(events[0].duplicateRemovals).toEqual(result.duplicateRemovals);
    expect(Object.isFrozen(events[0].duplicateRemovals?.[0])).toBe(true);
    await runtime.restore(result.commit.history, "undo"); await runtime.restore(result.commit.history, "redo");
    expect(events.slice(1).map(event => event.duplicateRemovals)).toEqual([undefined, undefined]);
  } finally {runtime.dispose();}
});
