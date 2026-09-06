import { expect, it } from "vitest";
import { createWorkbookRuntime, CalculationLimitError } from "../index";

it("reads sparse multi-ranges in row order with exact deduplication and retained values", async () => {
  const runtime = createWorkbookRuntime({rows: 100_000, cols: 20}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 99_999, col: 19, input: "7"}, {row: 0, col: 0, input: "5"},
    {row: 2, col: 0, input: "=A1*2"}, {row: 4, col: 0, input: "=1/0"},
  ]});
  const before = runtime.snapshot();
  const ranges = [{start: {row: 99_999, col: 19}, end: {row: 0, col: 0}},
    {start: {row: 0, col: 0}, end: {row: 2, col: 0}}];
  const entries = before.nonBlankCells("sheet-1", ranges);
  expect(entries.map(({row, col}) => [row, col])).toEqual([[0, 0], [2, 0], [4, 0], [99_999, 19]]);
  expect(entries[1].cell.value).toEqual({kind: "number", value: 10});
  expect(Object.isFrozen(entries[0].cell)).toBe(true);
  expect(() => before.nonBlankCells("sheet-1", ranges, 3)).toThrow(CalculationLimitError);
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [{row: 0, col: 0, input: "100"}]});
  expect(before.nonBlankCells("sheet-1", ranges)).toEqual(entries);
  expect(() => before.nonBlankCells("sheet-1", [{start: {row: 100_000, col: 0}, end: {row: 0, col: 0}}])).toThrow();
});

it("includes calculated-only and generated cells while excluding masked authored values", async () => {
  const {CellEditor} = await import("../internal/cell-store");
  const {readNonBlankCells} = await import("../read-nonblank-cells");
  const {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  const authored = new CellEditor<import("../model/workbook").AuthoredCell>(null);
  authored.set(0, 0, {content: {kind: "literal", input: "99", value: {kind: "number", value: 99}}});
  const calculated = new CellEditor<import("../model/workbook").CalculatedCell>(null);
  calculated.set(3, 0, {value: {kind: "number", value: 8}, spill: {kind: "child", anchor: {row: 2, col: 0}}});
  const generated = new CellEditor<import("../model/generated-sheet").GeneratedCell>(null);
  generated.set(1, 0, {pivotId: "p", value: {kind: "number", value: 5}, displayFormat: "0%"});
  const source = {cells: authored.finish().cells, calculated: calculated.finish().cells,
    generated: {cells: generated.finish().cells, regions: [{sheetId: "s", anchor: {row: 0, col: 0},
      range: {start: {row: 0, col: 0}, end: {row: 1, col: 0}}, height: 2, width: 1}]}};
  const ranges = [{start: {row: 0, col: 0}, end: {row: 1_000_000, col: 0}}];
  const entries = readNonBlankCells(source, ranges, 10, createCalculationBudget(resolveCalculationLimits()));
  expect(entries.map(({row, cell}) => [row, cell.value])).toEqual([[1, {kind: "number", value: 5}], [3, {kind: "number", value: 8}]]);
  expect(entries[0].cell.format?.displayFormat).toBe("0%");
  expect(() => readNonBlankCells(source, ranges, 10, createCalculationBudget(resolveCalculationLimits({maxCellReads: 1})))).toThrow("maxCellReads");
});

it("charges sparse index traversal even when every visited row has no selected column", async () => {
  const {CellEditor} = await import("../internal/cell-store");
  const {readNonBlankCells} = await import("../read-nonblank-cells");
  const {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  const authored = new CellEditor<import("../model/workbook").AuthoredCell>(null);
  for (let row = 0; row < 1000; row++) authored.set(row, 1, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
  const source = {cells: authored.finish().cells, calculated: null};
  const ranges = [{start: {row: 0, col: 0}, end: {row: 999, col: 0}}];
  expect(() => readNonBlankCells(source, ranges, 10,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 100})))).toThrow("maxExpressionSteps");
  expect(readNonBlankCells(source, ranges, 10, createCalculationBudget(resolveCalculationLimits()))).toEqual([]);
});
