import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";

it("moves 10,000 simple formulas under default limits without changing their values", async () => {
  const count = 10_000, sheetId = "sheet-1";
  const runtime = createWorkbookRuntime({rows: count + 2, cols: 3}, error => {throw error;});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: count}, (_, row) => [
    {row, col: 0, input: String(row + 1)}, {row, col: 1, input: `=A${row + 1}*2`},
  ]).flat()})).status).toBe("committed");
  const before = runtime.snapshot();
  const moved = await runtime.execute({kind: "range.move", sourceSheetId: sheetId,
    sourceRange: {start: {row: 0, col: 0}, end: {row: count - 1, col: 1}},
    targetSheetId: sheetId, targetStart: {row: 1, col: 0}});
  expect(moved.status, JSON.stringify(moved)).toBe("committed");
  const after = runtime.snapshot();
  for (let row = 0; row < count; row++) {
    expect(after.cell(sheetId, {row: row + 1, col: 1})).toMatchObject({
      input: `=A${row + 2}*2`, value: {kind: "number", value: (row + 1) * 2}});
  }
  expect(before.cell(sheetId, {row: 0, col: 1})?.input).toBe("=A1*2");
  expect(after.cell(sheetId, {row: 0, col: 1})).toBeUndefined();
}, 20_000);
