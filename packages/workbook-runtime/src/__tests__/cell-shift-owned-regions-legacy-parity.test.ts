import {expect, it, vi} from "vitest";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookRuntime, type WorkbookCommand} from "../index";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
const sheetId = "sheet-1";
async function commit(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), result = await runtime.execute(command);
  expect(result.status, JSON.stringify(result)).toBe("committed");
  if (result.status !== "committed") throw Error(JSON.stringify(result));
  const after = runtime.snapshot();
  expect((await runtime.restore(result.commit.history, "undo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(before.document());
  expect((await runtime.restore(result.commit.history, "redo")).status).toBe("committed");
  expect(runtime.snapshot().document()).toEqual(after.document());
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(after.document())), {formulaFunctionPacks: [aggregates]}, () => {});
  expect(loaded.status).toBe("loaded");
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {expect(loaded.runtime.snapshot().document()).toEqual(after.document());} finally {loaded.runtime.dispose();}
}
// Cell shifts expose a read-only availability query. Whole-axis availability
// is checked against a detached runtime because it has no separate query API.
async function canApply(runtime: WorkbookRuntime, command: WorkbookCommand) {
  if (command.kind === "range.shiftCells") return (await runtime.checkCellShift(command)).status === "available";
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: [aggregates]}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {return (await loaded.runtime.execute(command)).status === "committed";} finally {loaded.runtime.dispose();}
}
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = () => createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
async function reject(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const before = runtime.snapshot(), listener = vi.fn(), unsubscribe = runtime.subscribe(listener);
  try {
    expect(await canApply(runtime, command)).toBe(false);
    const result = await runtime.execute(command);
    expect(result.status).toBe("rejected");
    expect(runtime.snapshot()).toBe(before);
    expect(runtime.snapshot().document()).toEqual(before.document());
    expect(listener).not.toHaveBeenCalled();
    return result;
  } finally {unsubscribe();}
}
it("rejects interior whole-axis edits while allowing complete Pivot reports to move", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    for (const [row, col, input] of [[0, 0, "Region"], [0, 1, "Sales"], [1, 0, "East"], [1, 1, "10"], [2, 0, "West"], [2, 1, "20"]] as const)
      await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
    const fields = ["cell-shift-pivot-source:field:1", "cell-shift-pivot-source:field:2"];
    await commit(runtime, {kind: "pivot.create", sheetId: "sheet-2", name: "Pivot", anchor: {row: 2, col: 0},
      source: {kind: "range", sheetId, range: range(0, 0, 2, 1), fieldIds: fields},
      definition: {rowFieldIds: [fields[0]], columnFieldIds: [], filters: [],
        measures: [{id: "sales-sum", sourceFieldId: fields[1], caption: "Sum of Sales", summarizeBy: "sum"}]}});
    const report = runtime.snapshot().pivotReports()[0], region = report.range!;
    expect(region).not.toBeNull();
    expect(region.end.row).toBeGreaterThan(region.start.row);
    expect(region.end.col).toBeGreaterThan(region.start.col);
    const generated = () => {
      const values = [];
      for (let row = region.start.row; row <= region.end.row; row++) for (let col = region.start.col; col <= region.end.col; col++)
        values.push(runtime.snapshot().cell("sheet-2", {row, col}));
      return values;
    };
    const beforeReports = runtime.snapshot().pivotReports(), beforeValues = generated();
    for (const axis of ["row", "column"] as const) for (const operation of ["insert", "delete"] as const) {
      await reject(runtime, {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis, operation,
        index: axis === "row" ? region.start.row + 1 : region.start.col + 1, count: 1});
      expect(runtime.snapshot().pivotReports()).toEqual(beforeReports);
      expect(generated()).toEqual(beforeValues);
    }
    const batch = await reject(runtime, {kind: "workbook.batch", commands: [
      {kind: "cells.edit", sheetId, row: 10, col: 0, input: "must roll back"},
      {kind: "sheet.spliceAxis", sheetId: "sheet-2", axis: "row", operation: "delete", index: region.start.row + 1, count: 1},
    ]});
    expect(batch).toMatchObject({code: "invalidStructuralEdit", message: "Worksheet axis splice cannot edit inside Pivot output."});
    expect(runtime.snapshot().cell(sheetId, {row: 10, col: 0})).toBeUndefined();
    await reject(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0, 0)});
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0, 0, 0, 1)});
    expect(runtime.snapshot().document().pivotSources[report.sourceId]).toMatchObject({range: range(1, 0, 3, 1)});
    await commit(runtime, {kind: "range.shiftCells", sheetId: "sheet-2", axis: "row", operation: "insert", range: range(0, 0, 0, 9)});
    expect(runtime.snapshot().pivotReports()[0].anchor).toEqual({row: 3, col: 0});
  } finally {runtime.dispose();}
});
it("rejects shifts that would tear a merge or table across the lane", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "cells.edit", sheetId, row: 0, col: 0, input: "Name"});
    await commit(runtime, {kind: "cells.edit", sheetId, row: 0, col: 1, input: "Value"});
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 0, col: 0}, end: {row: 2, col: 1}, hasHeaders: true});
    await reject(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0, 0)});
    expect(runtime.snapshot().cell(sheetId, {row: 0, col: 0})?.value).toBe("Name");
  } finally {runtime.dispose();}
});
