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

it("intersects sparse used sources with a normalized local worksheet-space window", async () => {
  const runtime = createWorkbookRuntime({rows: 400, cols: 26}, () => {});
  const within = {start: {row: 0, col: 0}, end: {row: 1048575, col: 2}};
  try {
    expect(runtime.snapshot().usedRange(sheetId, within)).toBeNull();
    await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 0, input: "A1"}, {row: 2, col: 2, input: "C3"}, {row: 299, col: 6, input: "G300"}]});
    expect(runtime.snapshot().usedRange(sheetId, within)).toEqual({start: {row: 0, col: 0}, end: {row: 2, col: 2}});
    expect(runtime.snapshot().usedRange(sheetId)).toEqual({start: {row: 0, col: 0}, end: {row: 299, col: 6}});
    expect((await runtime.execute({kind: "cells.merge", sheetId, range: {start: {row: 0, col: 1}, end: {row: 4, col: 4}}, mode: "all", coveredContent: "discard"})).status).toBe("committed");
    expect(runtime.snapshot().usedRange(sheetId, within)).toEqual({start: {row: 0, col: 0}, end: {row: 4, col: 2}});
    expect(runtime.snapshot().usedRange(sheetId, {start: within.end, end: within.start})).toEqual({start: {row: 0, col: 0}, end: {row: 4, col: 2}});
    expect(runtime.snapshot().usedRange(sheetId, {start: {row: 500, col: 0}, end: {row: 600, col: 2}})).toBeNull();
    expect(() => runtime.snapshot().usedRange(sheetId, {...within, sheet: "Sheet1"})).toThrow(RangeError);
    for (const row of [-1, 1.5, 1048576, NaN]) expect(() => runtime.snapshot().usedRange(sheetId, {start: {row, col: 0}, end: within.end})).toThrow(RangeError);
  } finally {runtime.dispose();}
});

it.each(["borders", "conditional formats", "data validation"] as const)("intersects %s with within before extending used range", async source => {
  const runtime = createWorkbookRuntime({rows: 100, cols: 26}, () => {});
  try {
    const range = {start: {row: 1, col: 1}, end: {row: 9, col: 4}};
    const command = source === "borders"
      ? {kind: "cells.borders" as const, sheetId, writes: [{row: 9, col: 2, side: "bottom" as const, style: {color: "#ff0000"}}, {row: 50, col: 6, side: "bottom" as const, style: {color: "#ff0000"}}]}
      : source === "conditional formats"
        ? {kind: "conditionalFormat.create" as const, sheetId, definition: {ranges: [range], condition: {type: "blank" as const, operator: "blank" as const}, format: {bold: true}}}
        : {kind: "dataValidation.create" as const, sheetId, definition: {ranges: [range], condition: {kind: "boolean" as const}, allowBlank: true, invalidBehavior: "reject" as const}};
    expect((await runtime.execute(command)).status).toBe("committed");
    expect(runtime.snapshot().usedRange(sheetId, {start: {row: 5, col: 2}, end: {row: 20, col: 3}})).toEqual(
      source === "borders" ? {start: {row: 9, col: 2}, end: {row: 9, col: 2}} : {start: {row: 5, col: 2}, end: {row: 9, col: 3}});
    expect(runtime.snapshot().usedRange(sheetId, {start: {row: 60, col: 0}, end: {row: 99, col: 25}})).toBeNull();
  } finally {runtime.dispose();}
});
