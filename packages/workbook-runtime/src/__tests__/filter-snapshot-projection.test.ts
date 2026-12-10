import {expect, it} from "vitest";
import {FORMULA_FUNCTION_PACKS} from "@msheet/formula-packs-full-preset";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand, type WorkbookRuntime} from "../index";

const sheetId = "sheet-1";
const rect = (top: number, bottom: number, right = 1) => ({start: {row: top, col: 0}, end: {row: bottom, col: right}});
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  return result.commit.history;
}
async function historyReload(runtime: WorkbookRuntime, command: WorkbookCommand, check: (runtime: WorkbookRuntime) => void) {
  const before = runtime.snapshot().document(), history = await commit(runtime, command);
  const after = runtime.snapshot().document();
  check(runtime);
  expect((await runtime.restore(history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before);
  expect((await runtime.restore(history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after); check(runtime);
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after)), {formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(loaded.message);
  try {expect(loaded.runtime.snapshot().document()).toEqual(after); check(loaded.runtime);}
  finally {loaded.runtime.dispose();}
}
function visibility(runtime: WorkbookRuntime, expected: Record<number, boolean>, id = sheetId) {
  expect(runtime.snapshot().sheet(id).filteredRows).toEqual(expected);
  expect(runtime.snapshot().sheet(id).hiddenRows).toEqual({});
}
async function shiftFixture(labels = ["x", "y", "x", "y", "x"]) {
  const runtime = createWorkbookRuntime({rows: 30, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await commit(runtime, {kind: "cells.write", sheetId, writes: [
    {row: 3, col: 0, input: "K"}, {row: 3, col: 1, input: "T"},
    ...labels.flatMap((input, i) => [{row: i + 4, col: 0, input: `r${i + 5}`}, {row: i + 4, col: 1, input}]),
    {row: 15, col: 0, input: "new"}, {row: 15, col: 1, input: "y"},
  ]});
  await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, range: rect(3, 8), hasHeaders: true,
    criteria: {1: {type: "oneOf", values: ["x"]}}});
  visibility(runtime, labels[4] === "y" ? {5: true, 8: true} : {5: true, 7: true});
  return runtime;
}
it("G1 Excel delete-shift-up follows r6/r8 to rows 5/7 with exact history and strict reload", async () => {
  const runtime = await shiftFixture();
  try {
    await historyReload(runtime, {kind: "range.shiftCells", sheetId, range: rect(1, 1), axis: "row", operation: "delete"}, current => {
      visibility(current, {4: true, 6: true});
      expect(Object.keys(current.snapshot().document().sheets[sheetId].filters ?? {})).toEqual(["default"]);
      expect(current.snapshot().document().sheets[sheetId].filters?.default.range).toEqual(rect(2, 7));
      expect([3, 4, 5, 6, 7].map(row => [0, 1].map(col => current.snapshot().cell(sheetId, {row, col})?.value)))
        .toEqual([["r5", "x"], ["r6", "y"], ["r7", "x"], ["r8", "y"], ["r9", "x"]]);
    });
  } finally {runtime.dispose();}
});
it.each([
  {name: "above", row: 1, expected: {6: true, 8: true}, range: rect(4, 9)},
  {name: "through", row: 5, expected: {6: true, 8: true}, range: rect(3, 9)},
])("insert-shift-down $name range filter admits a visible row with history and strict reload", async scenario => {
  const runtime = await shiftFixture();
  try {
    await historyReload(runtime, {kind: "range.shiftCells", sheetId, range: rect(scenario.row, scenario.row), axis: "row", operation: "insert"}, current => {
      visibility(current, scenario.expected);
      expect(current.snapshot().document().sheets[sheetId].filters?.default.range).toEqual(scenario.range);
      expect(current.snapshot().cell(sheetId, {row: scenario.row, col: 0})).toBeUndefined();
      expect(current.snapshot().cell(sheetId, {row: 6, col: 0})?.value).toBe("r6");
      expect(current.snapshot().cell(sheetId, {row: 8, col: 0})?.value).toBe("r8");
    });
  } finally {runtime.dispose();}
});
it("staff x,y,x,x,y delete projects the last hidden record inside the new body with history and strict reload", async () => {
  const runtime = await shiftFixture(["x", "y", "x", "x", "y"]);
  try {
    await historyReload(runtime, {kind: "range.shiftCells", sheetId, range: rect(1, 1), axis: "row", operation: "delete"}, current => {
      visibility(current, {4: true, 7: true});
      expect(current.snapshot().document().sheets[sheetId].filters?.default.range).toEqual(rect(2, 7));
      expect(current.snapshot().cell(sheetId, {row: 7, col: 0})?.value).toBe("r9");
    });
  } finally {runtime.dispose();}
});
it("delete-shift drops the removed hidden record with history and strict reload", async () => {
  const runtime = await shiftFixture(["x", "y", "x", "x", "y"]);
  try {
    await historyReload(runtime, {kind: "range.shiftCells", sheetId, range: rect(8, 8), axis: "row", operation: "delete"}, current => {
      visibility(current, {5: true});
      expect(current.snapshot().document().sheets[sheetId].filters?.default.range).toEqual(rect(3, 7));
    });
  } finally {runtime.dispose();}
});
it("paste insertCells over a filtered body projects old flags and admits pasted y visibly through history and reload", async () => {
  const runtime = await shiftFixture();
  try {
    await historyReload(runtime, {kind: "range.paste", source: runtime.snapshot().captureRange(sheetId, rect(15, 15)),
      targetSheetId: sheetId, targetStart: {row: 5, col: 0}, targetPlacement: {kind: "insertCells", shift: "down"}}, current => {
      visibility(current, {6: true, 8: true});
      expect(current.snapshot().document().sheets[sheetId].filters?.default.range).toEqual(rect(3, 9));
      expect([5, 6].map(row => [0, 1].map(col => current.snapshot().cell(sheetId, {row, col})?.value))).toEqual([["new", "y"], ["r6", "y"]]);
    });
  } finally {runtime.dispose();}
});
it("P10 delete-shift of a criterion column clears the entire snapshot while another criterion remains", async () => {
  const runtime = await shiftFixture();
  try {
    await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId}, criteria: {0: {type: "nonBlank"}, 1: {type: "equals", value: "x"}}});
    await historyReload(runtime, {kind: "range.shiftCells", sheetId, range: {start: {row: 3, col: 1}, end: {row: 8, col: 1}}, axis: "column", operation: "delete"}, current => {
      visibility(current, {});
      expect(current.snapshot().document().sheets[sheetId].filters?.default.criteria).toEqual({0: {type: "nonBlank"}});
      expect(current.snapshot().document().sheets[sheetId].filters?.default.range).toEqual(rect(3, 8, 0));
    });
  } finally {runtime.dispose();}
});
it.each(["range", "table"] as const)("inferred record-following compaction for %s keeps surviving hidden record through history and strict reload", async kind => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["K", "T"], ["a", "x"], ["a", "x"], ["b", "x"], ["c", "y"]]
      .flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
    if (kind === "table") await commit(runtime, {kind: "table.create", sheetId, ...rect(0, 4)});
    await commit(runtime, {kind: "filter.set", target: kind === "table" ? {kind, sheetId, tableId: "table-1"} : {kind, sheetId},
      ...(kind === "range" ? {range: rect(0, 4), hasHeaders: true} : {}), criteria: {1: {type: "equals", value: "x"}}});
    visibility(runtime, {4: true});
    await historyReload(runtime, kind === "table" ? {kind: "table.removeDuplicates", tableId: "table-1", columnIndexes: [0, 1]} :
      {kind: "range.removeDuplicates", sheetId, range: rect(0, 4), hasHeaders: true, columnIndexes: [0, 1]}, current => {
      visibility(current, {3: true});
      const document = current.snapshot().document();
      expect(Object.keys(document.tables)).toEqual(kind === "table" ? ["table-1"] : []);
      expect(Object.keys(document.sheets[sheetId].filters ?? {})).toEqual(kind === "range" ? ["default"] : []);
      expect(kind === "table" ? document.tables["table-1"].range : document.sheets[sheetId].filters?.default.range).toEqual(kind === "table" ? rect(0, 3) : rect(0, 4));
      expect([1, 2, 3, 4].map(row => [0, 1].map(col => current.snapshot().cell(sheetId, {row, col})?.value)))
        .toEqual([["a", "x"], ["b", "x"], ["c", "y"], [undefined, undefined]]);
    });
  } finally {runtime.dispose();}
});
it.each(["range", "table"] as const)("inferred record-following compaction for %s drops a removed hidden record through history and strict reload", async kind => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 8, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  try {
    await commit(runtime, {kind: "cells.write", sheetId, writes: [["K", "T"], ["a", "x"], ["a", "y"], ["b", "x"], ["c", "x"]]
      .flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
    if (kind === "table") await commit(runtime, {kind: "table.create", sheetId, ...rect(0, 4)});
    await commit(runtime, {kind: "filter.set", target: kind === "table" ? {kind, sheetId, tableId: "table-1"} : {kind, sheetId},
      ...(kind === "range" ? {range: rect(0, 4), hasHeaders: true} : {}), criteria: {1: {type: "equals", value: "x"}}});
    visibility(runtime, {2: true});
    await historyReload(runtime, kind === "table" ? {kind: "table.removeDuplicates", tableId: "table-1", columnIndexes: [0]} :
      {kind: "range.removeDuplicates", sheetId, range: rect(0, 4), hasHeaders: true, columnIndexes: [0]}, current => {
      visibility(current, {});
      expect([1, 2, 3, 4].map(row => current.snapshot().cell(sheetId, {row, col: 0})?.value)).toEqual(["a", "b", "c", undefined]);
    });
  } finally {runtime.dispose();}
});
it.each(["range", "table"] as const)("cross-sheet whole-row cut clears overwritten %s flags and arrives visible with history and reload", async kind => {
  const runtime = await shiftFixture();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Destination"});
    const destination = "sheet-2";
    await commit(runtime, {kind: "cells.write", sheetId: destination, writes: [["K", "T"], ["a", "y"], ["b", "y"], ["c", "x"]]
      .flatMap((values, row) => values.map((input, col) => ({row, col, input})))});
    if (kind === "table") await commit(runtime, {kind: "table.create", sheetId: destination, ...rect(0, 3)});
    await commit(runtime, {kind: "filter.set", target: kind === "table" ? {kind, sheetId: destination, tableId: "table-1"} : {kind, sheetId: destination},
      ...(kind === "range" ? {range: rect(0, 3), hasHeaders: true} : {}), criteria: {1: {type: "equals", value: "x"}}});
    visibility(runtime, {1: true, 2: true}, destination);
    await historyReload(runtime, {kind: "range.move", sourceSheetId: sheetId, targetSheetId: destination,
      sourceRange: {start: {row: 5, col: 0}, end: {row: 5, col: 16383}}, targetStart: {row: 1, col: 0}}, current => {
      visibility(current, {2: true}, destination);
      visibility(current, {7: true});
      expect(current.snapshot().cell(destination, {row: 1, col: 0})?.value).toBe("r6");
      expect(current.snapshot().cell(destination, {row: 1, col: 1})?.value).toBe("y");
      expect(current.snapshot().cell(sheetId, {row: 5, col: 0})).toBeUndefined();
    });
  } finally {runtime.dispose();}
});

it.each([
  {name: "partial-cell cross-sheet", sourceRange: rect(5, 5), targetRow: 1},
  {name: "whole-row source header", sourceRange: rect(3, 3, 16383), targetRow: 1},
  {name: "whole-row destination header", sourceRange: rect(5, 5, 16383), targetRow: 0},
])("cross-sheet cut retains the $name guard and exact published state", async scenario => {
  const runtime = await shiftFixture();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Destination"});
    await commit(runtime, {kind: "filter.set", target: {kind: "range", sheetId: "sheet-2"}, range: rect(0, 3), hasHeaders: true,
      criteria: {1: {type: "equals", value: "x"}}});
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.move", sourceSheetId: sheetId, targetSheetId: "sheet-2",
      sourceRange: scenario.sourceRange, targetStart: {row: scenario.targetRow, col: 0}});
    expect(result.status).toBe("rejected");
    expect(runtime.snapshot().document()).toEqual(before);
    visibility(runtime, {5: true, 7: true});
    visibility(runtime, {1: true, 2: true, 3: true}, "sheet-2");
  } finally {runtime.dispose();}
});
