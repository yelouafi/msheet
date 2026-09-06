import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1", range = {start: {row: 0, col: 0}, end: {row: 0, col: 8}};
const cell = (col: number) => ({start: {row: 0, col}, end: {row: 0, col}});

it("classifies constants and formula results by value type without treating empty results as blanks", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  expect((await runtime.execute({kind: "cells.write", sheetId, writes: ["1", "text", "TRUE", "=1/0", '=\"\"', "=SEQUENCE(1,2)"].map((input, col) => ({row: 0, col, input}))})).status).toBe("committed");
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 0, col: 8, format: {bold: true}}]});
  const before = runtime.snapshot();
  expect(before.specialCellRanges(sheetId, [range], "constants")).toEqual([{start: cell(0).start, end: cell(2).end}]);
  expect(before.specialCellRanges(sheetId, [range], "constants", {valueTypes: ["numbers"]})).toEqual([cell(0)]);
  expect(before.specialCellRanges(sheetId, [range], "constants", {valueTypes: ["text"]})).toEqual([cell(1)]);
  expect(before.specialCellRanges(sheetId, [range], "constants", {valueTypes: ["logicals"]})).toEqual([cell(2)]);
  expect(before.specialCellRanges(sheetId, [range], "formulas")).toEqual([{start: cell(3).start, end: cell(6).end}]);
  expect(before.specialCellRanges(sheetId, [range], "formulas", {valueTypes: ["text"]})).toEqual([cell(4)]);
  expect(before.specialCellRanges(sheetId, [range], "errors")).toEqual([cell(3)]);
  expect(before.specialCellRanges(sheetId, [range], "blanks")).toEqual([{start: cell(7).start, end: cell(8).end}]);
  expect(before.specialCellRanges(sheetId, [range], "constants", {valueTypes: []})).toEqual([]);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 0, col: 7, input: "new"}]});
  expect(before.specialCellRanges(sheetId, [range], "blanks")).toEqual([{start: cell(7).start, end: cell(8).end}]);
  expect(runtime.snapshot().specialCellRanges(sheetId, [range], "blanks")).toEqual([cell(8)]);
});

it("unions validation intersections and overlapping selections without filling gaps", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "dataValidation.create", sheetId, definition: {ranges: [
    {start: {row: 1, col: 1}, end: {row: 3, col: 3}}, {start: {row: 2, col: 2}, end: {row: 4, col: 4}},
  ], condition: {kind: "boolean"}, invalidBehavior: "reject", allowBlank: true}});
  const search = [{start: {row: 2, col: 0}, end: {row: 2, col: 8}}, {start: {row: 2, col: 3}, end: {row: 2, col: 5}}];
  const found = runtime.snapshot().specialCellRanges(sheetId, search, "dataValidation");
  expect(found).toEqual([{start: {row: 2, col: 1}, end: {row: 2, col: 4}}]);
  expect(Object.isFrozen(found[0].end)).toBe(true);
  expect(runtime.snapshot().specialCellRanges(sheetId, search, "constants")).toEqual([]);
});

it("computes sparse blank complements across huge ranges and bounds materialization", async () => {
  const runtime = createWorkbookRuntime({rows: 1000000, cols: 10000}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 5, col: 5, input: "x"}]});
  const area = {start: {row: 0, col: 0}, end: {row: 999999, col: 9999}};
  const found = runtime.snapshot().specialCellRanges(sheetId, [area], "blanks");
  expect(found).toEqual([
    {start: {row: 0, col: 0}, end: {row: 4, col: 9999}},
    {start: {row: 5, col: 0}, end: {row: 5, col: 4}}, {start: {row: 5, col: 6}, end: {row: 5, col: 9999}},
    {start: {row: 6, col: 0}, end: {row: 999999, col: 9999}},
  ]);
  const limited = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxMaterializedCells: 1}}, () => {});
  const before = limited.snapshot();
  expect(() => before.specialCellRanges(sheetId, [range], "blanks")).toThrow("maxMaterializedCells");
  expect(limited.snapshot()).toBe(before);
  expect(() => before.specialCellRanges(sheetId, [{...range, sheet: "foreign"}], "blanks")).toThrow("local");
  expect(() => before.specialCellRanges(sheetId, [range], "bad" as never)).toThrow("kind");
});
it("returns exact nonoverlapping blank membership for reversed and overlapping areas", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  const writes = [{row: 1, col: 3, input: "a"}, {row: 1, col: 1, input: "b"}, {row: 3, col: 2, input: "c"}, {row: 3, col: 4, input: "d"}];
  await runtime.execute({kind: "cells.write", sheetId, writes});
  const areas = [{start: {row: 4, col: 4}, end: {row: 1, col: 1}}, {start: {row: 3, col: 3}, end: {row: 5, col: 5}}];
  const found = runtime.snapshot().specialCellRanges(sheetId, areas, "blanks");
  for (let row = 0; row < 7; row++) for (let col = 0; col < 7; col++) {
    const selected = row >= 1 && row <= 4 && col >= 1 && col <= 4 || row >= 3 && row <= 5 && col >= 3 && col <= 5;
    const occupied = writes.some(cell => cell.row === row && cell.col === col);
    const membership = found.filter(area => row >= area.start.row && row <= area.end.row && col >= area.start.col && col <= area.end.col).length;
    expect(membership).toBe(selected && !occupied ? 1 : 0);
  }
});
