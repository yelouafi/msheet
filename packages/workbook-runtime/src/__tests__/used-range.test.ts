import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1";
const range = (row: number, col: number) => ({start: {row, col}, end: {row, col}});

it("includes explicit formats, merge extents, border owners and rule ranges without expanding cells", async () => {
  const runtime = createWorkbookRuntime({rows: 1000000, cols: 20}, () => {});
  const empty = runtime.snapshot(); expect(empty.usedRange(sheetId)).toBeNull();
  const commands = [
    {kind: "cells.format" as const, sheetId, writes: [{row: 2, col: 3, format: {bold: true}}]},
    {kind: "cells.merge" as const, sheetId, range: {start: {row: 4, col: 5}, end: {row: 5, col: 6}}, mode: "all" as const, coveredContent: "reject" as const},
    {kind: "cells.borders" as const, sheetId, writes: [{row: 8, col: 8, side: "bottom" as const, style: {color: "#ff0000"}}]},
    {kind: "conditionalFormat.create" as const, sheetId, definition: {ranges: [range(10, 9)], condition: {type: "blank" as const, operator: "blank" as const}, format: {bold: true}}},
    {kind: "dataValidation.create" as const, sheetId, definition: {ranges: [{start: {row: 0, col: 1}, end: {row: 999999, col: 1}}], condition: {kind: "boolean" as const}, allowBlank: true, invalidBehavior: "reject" as const}},
  ];
  const ends = [{row: 2, col: 3}, {row: 5, col: 6}, {row: 8, col: 8}, {row: 10, col: 9}, {row: 999999, col: 9}];
  for (let index = 0; index < commands.length; index++) {
    expect((await runtime.execute(commands[index])).status).toBe("committed");
    expect(runtime.snapshot().usedRange(sheetId)?.end).toEqual(ends[index]);
  }
  expect(runtime.snapshot().usedRange(sheetId)?.start).toEqual({row: 0, col: 1});
  expect(empty.usedRange(sheetId)).toBeNull();
  expect(Object.isFrozen(runtime.snapshot().usedRange(sheetId)?.end)).toBe(true);
  expect(() => empty.usedRange("missing")).toThrow("does not exist");
});

it("includes spill children and retracts extents on undo while retaining old snapshots", async () => {
  const runtime = createWorkbookRuntime({rows: 20, cols: 20, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  const result = await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 2, input: "=SEQUENCE(3,4)"}]});
  if (result.status !== "committed") throw new Error("Expected commit");
  const before = runtime.snapshot(), expected = {start: {row: 1, col: 2}, end: {row: 3, col: 5}};
  expect(before.usedRange(sheetId)).toEqual(expected);
  await runtime.restore(result.commit.history, "undo"); expect(runtime.snapshot().usedRange(sheetId)).toBeNull();
  expect(before.usedRange(sheetId)).toEqual(expected);
  await runtime.restore(result.commit.history, "redo"); expect(runtime.snapshot().usedRange(sheetId)).toEqual(expected);
});

it("bounds sparse traversal and rejects without exposing a partial extent", async () => {
  const { readUsedRange } = await import("../read-used-range");
  const { createCalculationBudget, resolveCalculationLimits } = await import("../model/calculation-limits");
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.borders", sheetId, writes: [
    {row: 1, col: 1, side: "bottom", style: {color: "#ff0000"}},
    {row: 8, col: 8, side: "bottom", style: {color: "#ff0000"}},
  ]});
  const before = runtime.snapshot();
  const sheet = {...before.sheet(sheetId), cells: null, gridRows: 10, gridCols: 10};
  expect(() => readUsedRange(sheet, {cells: null, calculated: null},
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 1})))).toThrow("maxExpressionSteps");
  expect(runtime.snapshot()).toBe(before);
  expect(before.usedRange(sheetId)).toEqual({start: {row: 1, col: 1}, end: {row: 8, col: 8}});
});
