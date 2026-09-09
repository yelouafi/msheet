import {expect, it} from "vitest";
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
// The replacement has no separate canInsertCells API. Validate the same semantic
// command against a detached reconstructed runtime to prove the dry-run outcome.
async function canApply(runtime: WorkbookRuntime, command: WorkbookCommand) {
  const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(runtime.snapshot().document())), {formulaFunctionPacks: [aggregates]}, () => {});
  if (loaded.status !== "loaded") throw Error(JSON.stringify(loaded));
  try {return (await loaded.runtime.execute(command)).status === "committed";} finally {loaded.runtime.dispose();}
}
const range = (row: number, col: number, endRow = row, endCol = col) => ({start: {row, col}, end: {row: endRow, col: endCol}});
const create = () => createWorkbookRuntime({rows: 20, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
async function cells(runtime: WorkbookRuntime, values: readonly (readonly [number, number, string])[]) {
  for (const [row, col, input] of values) await commit(runtime, {kind: "cells.edit", sheetId, row, col, input});
}
it("inserts blank cells down and rewrites same-sheet and cross-sheet references", async () => {
  const runtime = create();
  try {
    await commit(runtime, {kind: "sheet.create", name: "Sheet2"});
    await commit(runtime, {kind: "sheet.rename", sheetId: "sheet-2", name: "Summary"});
    await cells(runtime, [[0, 0, "10"], [1, 0, "20"], [0, 1, "fixed"], [0, 3, "=A1+$A$2"], [1, 3, "=SUM(A1:B2)"]]);
    await commit(runtime, {kind: "cells.edit", sheetId: "sheet-2", row: 0, col: 0, input: "=Sheet1!A1"});
    const command: WorkbookCommand = {kind: "range.shiftCells", sheetId, axis: "row", operation: "insert", range: range(0, 0)};
    const before = runtime.snapshot();
    expect(await canApply(runtime, command)).toBe(true);
    expect(runtime.snapshot()).toBe(before);
    await commit(runtime, command);
    const after = runtime.snapshot();
    expect(after.cell(sheetId, {row: 0, col: 0})).toBeUndefined();
    expect(after.cell(sheetId, {row: 1, col: 0})?.value).toEqual({kind: "number", value: 10});
    expect(after.cell(sheetId, {row: 2, col: 0})?.value).toEqual({kind: "number", value: 20});
    expect(after.cell(sheetId, {row: 0, col: 1})?.value).toBe("fixed");
    expect(after.cell(sheetId, {row: 0, col: 3})?.input).toBe("=A2+$A$3");
    expect(after.cell(sheetId, {row: 1, col: 3})?.input).toBe("=SUM(A1:B3)");
    expect(after.cell("sheet-2", {row: 0, col: 0})?.input).toBe("=Sheet1!A2");
  } finally {runtime.dispose();}
});
it("deletes cells left, keeps other rows fixed, and invalidates removed references", async () => {
  const runtime = create();
  try {
    await cells(runtime, [[0, 0, "A"], [0, 1, "B"], [0, 2, "C"], [1, 0, "unchanged"], [2, 0, "=B1"], [2, 1, "=C1"]]);
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "column", operation: "delete", range: range(0, 1)});
    const after = runtime.snapshot();
    expect(after.cell(sheetId, {row: 0, col: 0})?.value).toBe("A");
    expect(after.cell(sheetId, {row: 0, col: 1})?.value).toBe("C");
    expect(after.cell(sheetId, {row: 0, col: 2})).toBeUndefined();
    expect(after.cell(sheetId, {row: 1, col: 0})?.value).toBe("unchanged");
    expect(after.cell(sheetId, {row: 2, col: 0})?.input).toBe("=#REF!");
    expect(after.cell(sheetId, {row: 2, col: 1})?.input).toBe("=B1");
  } finally {runtime.dispose();}
});
it("inserts right and deletes up without moving cells outside the selected lanes", async () => {
  const runtime = create();
  try {
    await cells(runtime, [[0, 1, "B1"], [1, 1, "B2"], [2, 1, "fixed row"], [3, 0, "=B1"]]);
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "column", operation: "insert", range: range(0, 1, 1, 1)});
    const inserted = runtime.snapshot();
    expect(inserted.cell(sheetId, {row: 0, col: 1})).toBeUndefined();
    expect(inserted.cell(sheetId, {row: 0, col: 2})?.value).toBe("B1");
    expect(inserted.cell(sheetId, {row: 1, col: 2})?.value).toBe("B2");
    expect(inserted.cell(sheetId, {row: 2, col: 1})?.value).toBe("fixed row");
    expect(inserted.cell(sheetId, {row: 3, col: 0})?.input).toBe("=C1");
    await cells(runtime, [[5, 0, "remove"], [6, 0, "move up"], [6, 1, "fixed column"]]);
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "row", operation: "delete", range: range(5, 0)});
    expect(runtime.snapshot().cell(sheetId, {row: 5, col: 0})?.value).toBe("move up");
    expect(runtime.snapshot().cell(sheetId, {row: 6, col: 1})?.value).toBe("fixed column");
  } finally {runtime.dispose();}
});
it("moves a fully contained table right and back left", async () => {
  const runtime = create();
  try {
    await cells(runtime, [[2, 2, "Name"], [2, 3, "Value"], [3, 2, "Tea"], [3, 3, "2"]]);
    await commit(runtime, {kind: "table.create", sheetId, start: {row: 2, col: 2}, end: {row: 4, col: 3}, hasHeaders: true});
    const lane = range(2, 0, 4, 0);
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "column", operation: "insert", range: lane});
    expect(runtime.snapshot().document().tables["table-1"].range).toEqual(range(2, 3, 4, 4));
    await commit(runtime, {kind: "range.shiftCells", sheetId, axis: "column", operation: "delete", range: lane});
    expect(runtime.snapshot().document().tables["table-1"].range).toEqual(range(2, 2, 4, 3));
  } finally {runtime.dispose();}
});
