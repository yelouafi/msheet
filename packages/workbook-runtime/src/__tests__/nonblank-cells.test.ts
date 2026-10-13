import { expect, it } from "vitest";
import { createWorkbookRuntime, CalculationLimitError } from "../index";

it("charges actual directory, block and candidate work without metering sort comparisons", async () => {
  const {CellEditor, storedCellsInRange} = await import("../internal/cell-store");
  const {readNonBlankCells} = await import("../read-nonblank-cells");
  const {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  const authored = new CellEditor<import("../model/workbook").AuthoredCell>(null);
  for (const row of [3, 1, 2, 0]) authored.set(row, 0, {content: {kind: "literal", input: "7", value: {kind: "number", value: 7}}});
  const source = {cells: authored.finish().cells, calculated: null};
  const range = {start: {row: 0, col: 0}, end: {row: 3, col: 0}};
  let visits = 0;
  expect([...storedCellsInRange(source.cells, 0, 0, 3, 0, () => visits++)]).toHaveLength(4);
  // One column leaf, one band leaf, one block and four occupied slots.
  expect(visits).toBe(7);
  // One range setup and four candidate deduplications add five steps.
  expect(readNonBlankCells(source, [range], 4, createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 12})))
    .map(({row, col, cell}) => [row, col, cell.value])).toEqual([
      [0, 0, {kind: "number", value: 7}], [1, 0, {kind: "number", value: 7}],
      [2, 0, {kind: "number", value: 7}], [3, 0, {kind: "number", value: 7}],
    ]);
  expect(() => readNonBlankCells(source, [range], 4, createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 11}))))
    .toThrow("maxExpressionSteps");
});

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

it("prunes excluded columns cheaply and exhausts a budget on reachable occupied work", async () => {
  const {CellEditor} = await import("../internal/cell-store");
  const {readNonBlankCells} = await import("../read-nonblank-cells");
  const {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  const authored = new CellEditor<import("../model/workbook").AuthoredCell>(null);
  for (let row = 0; row < 1000; row++) authored.set(row, 1, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
  const source = {cells: authored.finish().cells, calculated: null};
  const excluded = [{start: {row: 0, col: 0}, end: {row: 999, col: 0}}];
  expect(readNonBlankCells(source, excluded, 10,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 100})))).toEqual([]);
  const selected = [{start: {row: 0, col: 1}, end: {row: 999, col: 1}}];
  expect(() => readNonBlankCells(source, selected, 1000,
    createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 100})))).toThrow("maxExpressionSteps");
});

it("filters presentation candidates without losing changed or retained sparse subtrees", async () => {
  const runtime = createWorkbookRuntime({rows: 2000, cols: 3}, () => {}), sheetId = "sheet-1";
  await runtime.execute({kind: "cells.write", sheetId, writes: Array.from({length: 2000}, (_, row) => ({row, col: 0, input: String(row)}))});
  const range = {start: {row: 0, col: 0}, end: {row: 1999, col: 2}};
  const filter = {formatFields: ["wrapStyle", "fontSize"] as const, multilineText: true, multilineDisplayFormat: true};
  const before = runtime.snapshot();
  expect(before.nonBlankCells(sheetId, [range], 1, filter)).toEqual([]);
  await runtime.execute({kind: "workbook.batch", commands: [
    {kind: "cells.formatRanges", sheetId, ranges: [{start: {row: 1000, col: 0}, end: {row: 1000, col: 0}}], format: {wrapStyle: "wrap"}},
    {kind: "cells.write", sheetId, writes: [{row: 1999, col: 1, input: "first\nsecond"}, {row: 0, col: 2, input: "=B2000"}]},
  ]});
  const after = runtime.snapshot(), selected = after.nonBlankCells(sheetId, [range], undefined, filter);
  expect(selected.map(({row, col}) => [row, col])).toEqual([[0, 2], [1000, 0], [1999, 1]]);
  expect(selected).toEqual(after.nonBlankCells(sheetId, [range]).filter(({cell}) => cell.format?.wrapStyle !== undefined
    || typeof cell.value === "string" && cell.value.includes("\n")));
  expect(before.nonBlankCells(sheetId, [range], 1, filter)).toEqual([]);
  expect(() => after.nonBlankCells(sheetId, [range], 2, filter)).toThrow(CalculationLimitError);
  await runtime.execute({kind: "cells.clearAll", sheetId, ranges: [range]});
  expect(runtime.snapshot().nonBlankCells(sheetId, [range], 1, filter)).toEqual([]);
  expect(after.nonBlankCells(sheetId, [range], undefined, filter)).toEqual(selected);
  const included = before.nonBlankCells(sheetId, [range], 1, {...filter, includeRanges: [{start: {row: 1900, col: 0}, end: {row: 1900, col: 0}}]});
  expect(included).toEqual([{row: 1900, col: 0, cell: before.cell(sheetId, {row: 1900, col: 0})}]);
  expect(() => before.nonBlankCells(sheetId, [range], 1, {...filter, includeRanges: [{start: {row: 2000, col: 0}, end: {row: 2000, col: 0}}]})).toThrow();
  runtime.dispose();
});


it("keeps a narrow filtered read bounded when unrelated sparse cells are numerous", async () => {
  const {CellEditor} = await import("../internal/cell-store");
  const {createNonBlankCellFilter} = await import("../nonblank-cell-filter");
  const {readNonBlankCells} = await import("../read-nonblank-cells");
  const {createCalculationBudget, resolveCalculationLimits} = await import("../model/calculation-limits");
  const authored = new CellEditor<import("../model/workbook").AuthoredCell>(null);
  for (let row = 0; row < 2000; row++) authored.set(row, 0, {content: {kind: "literal", input: "1", value: {kind: "number", value: 1}}});
  const source = {cells: authored.finish().cells, calculated: null};
  const budget = createCalculationBudget(resolveCalculationLimits({maxExpressionSteps: 200}));
  const filter = createNonBlankCellFilter(source, {formatFields: ["fontFamily"]}, budget, {rows: 2000, columns: 3});
  expect(readNonBlankCells(source, [{start: {row: 1000, col: 0}, end: {row: 1000, col: 0}}], 1, budget, filter)).toEqual([]);
});
