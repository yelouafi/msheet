import {expect, it} from "vitest";
import {DEFAULT_WORKSHEET_PRINT_SETTINGS} from "@msheet/core/print-settings";
import {createWorkbookRuntime, loadWorkbookRuntime, type WorkbookCommand} from "../index";
const sheetId = "sheet-1";
const columns = {start: {row: 0, col: 0}, end: {row: 1048575, col: 2}};
const rows = {start: {row: 0, col: 0}, end: {row: 2, col: 16383}};
it("admits whole print axes, roundtrips native data and rejects partial beyond-grid intervals", async () => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    expect((await runtime.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [columns, rows]}})).status).toBe("committed");
    const before = runtime.snapshot();
    expect(before.sheet(sheetId).printSettings?.printArea).toEqual([columns, rows]);
    const loaded = loadWorkbookRuntime(JSON.parse(JSON.stringify(before.document())), {}, () => {});
    expect(loaded.status).toBe("loaded");
    if (loaded.status !== "loaded") throw Error(loaded.message);
    expect(loaded.runtime.snapshot().document()).toEqual(before.document()); loaded.runtime.dispose();
    for (const area of [{start: {row: 0, col: 0}, end: {row: 100, col: 2}}, {start: {row: 5, col: 0}, end: {row: 1048575, col: 2}},
      {start: {row: 0, col: 0}, end: {row: 2, col: 26}}, {start: {row: 0, col: 5}, end: {row: 2, col: 16383}}]) {
      expect(await runtime.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [area]}})).toMatchObject({status: "rejected", code: "invalidPrintSettings"});
      expect(runtime.snapshot()).toBe(before);
    }
  } finally {runtime.dispose();}
});
it.each([
  {name: "insert rows at 1", area: columns, axis: "row", operation: "insert", index: 0, count: 1, expected: [columns]},
  {name: "delete rows 2:3", area: columns, axis: "row", operation: "delete", index: 1, count: 2, expected: [columns]},
  {name: "delete column B", area: columns, axis: "column", operation: "delete", index: 1, count: 1, expected: [{start: {row: 0, col: 0}, end: {row: 1048575, col: 1}}]},
  {name: "insert column A", area: columns, axis: "column", operation: "insert", index: 0, count: 1, expected: [{start: {row: 0, col: 1}, end: {row: 1048575, col: 3}}]},
  {name: "delete columns A:C", area: columns, axis: "column", operation: "delete", index: 0, count: 3, expected: []},
  {name: "insert row at 1", area: rows, axis: "row", operation: "insert", index: 0, count: 1, expected: [{start: {row: 1, col: 0}, end: {row: 3, col: 16383}}]},
  {name: "insert column on whole rows", area: rows, axis: "column", operation: "insert", index: 0, count: 1, expected: [rows]},
] as const)("projects whole print areas: $name with exact undo/redo", async ({area, axis, operation, index, count, expected}) => {
  await checkHistory(area, {kind: "sheet.spliceAxis", sheetId, axis, operation, index, count}, expected);
});
it.each([
  {name: "down A5", axis: "row", operation: "insert", cell: {row: 4, col: 0}},
  {name: "right A5", axis: "column", operation: "insert", cell: {row: 4, col: 0}},
  {name: "up B5", axis: "row", operation: "delete", cell: {row: 4, col: 1}},
] as const)("keeps whole print areas under cell shift $name with exact undo/redo", async ({axis, operation, cell}) => {
  await checkHistory(columns, {kind: "range.shiftCells", sheetId, axis, operation, range: {start: cell, end: cell}}, [columns]);
});
it.each([
  {name: "right at E1", axis: "column", operation: "insert", cell: {row: 0, col: 4}, expectedCells: [{row: 0, col: 5, input: "E1"}, {row: 1, col: 1, input: "B2"}, {row: 2, col: 1, input: "B3"}]},
  {name: "down at B2", axis: "row", operation: "insert", cell: {row: 1, col: 1}, expectedCells: [{row: 0, col: 4, input: "E1"}, {row: 2, col: 1, input: "B2"}, {row: 3, col: 1, input: "B3"}]},
  {name: "up at B2", axis: "row", operation: "delete", cell: {row: 1, col: 1}, expectedCells: [{row: 0, col: 4, input: "E1"}, {row: 1, col: 1, input: "B3"}]},
] as const)("keeps whole-row print settings under cell shift $name with exact undo/redo", async ({axis, operation, cell, expectedCells}) => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const settings = {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [{start: {row: 0, col: 0}, end: {row: 2, col: 16383}}]};
    expect((await runtime.execute({kind: "sheet.setPrintSettings", sheetId, settings})).status).toBe("committed");
    expect((await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 4, input: "E1"}, {row: 1, col: 1, input: "B2"}, {row: 2, col: 1, input: "B3"}]})).status).toBe("committed");
    const before = runtime.snapshot().document();
    const result = await runtime.execute({kind: "range.shiftCells", sheetId, axis, operation, range: {start: cell, end: cell}});
    expect(result.status).toBe("committed");
    if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot().document();
    expect(after.sheets[sheetId].printSettings).toEqual(settings);
    expect(runtime.snapshot().cells(sheetId, {start: {row: 0, col: 0}, end: {row: 99, col: 25}})
      .map(({row, col, cell}) => ({row, col, input: cell.input}))).toEqual(expectedCells);
    await runtime.restore(result.commit.history, "undo");
    expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo");
    expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
});

async function checkHistory(area: typeof columns, command: WorkbookCommand, expected: readonly typeof columns[]) {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    expect((await runtime.execute({kind: "sheet.setPrintSettings", sheetId, settings: {...DEFAULT_WORKSHEET_PRINT_SETTINGS, printArea: [area]}})).status).toBe("committed");
    // A real shifted cell makes even coverage-preserving cell shifts observable.
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 0, input: "A6"}, {row: 4, col: 2, input: "C5"}, {row: 5, col: 1, input: "B6"}]});
    const before = runtime.snapshot().document(), result = await runtime.execute(command);
    expect(result.status).toBe("committed"); if (result.status !== "committed") throw Error(JSON.stringify(result));
    const after = runtime.snapshot().document(); expect(after.sheets[sheetId].printSettings?.printArea).toEqual(expected);
    await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().document()).toEqual(before);
    await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().document()).toEqual(after);
  } finally {runtime.dispose();}
}
