import { expect, it } from "vitest";
import { FORMULA_FUNCTION_PACKS } from "@msheet/formula-packs-full-preset";
import { createWorkbookRuntime } from "../index";
const sheetId = "sheet-1";

it("expands through adjacent data, includes holes and stops at blank boundaries", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [
    {row: 1, col: 1, input: "Header"}, {row: 2, col: 1, input: "0"}, {row: 3, col: 1, input: "FALSE"},
    {row: 1, col: 2, input: "Other"}, {row: 3, col: 2, input: "x"}, {row: 6, col: 1, input: "separate"},
  ]});
  const before = runtime.snapshot(), expected = {start: {row: 1, col: 1}, end: {row: 3, col: 2}};
  expect(before.currentRegion(sheetId, {row: 2, col: 2})).toEqual(expected);
  expect(before.currentRegion(sheetId, {row: 3, col: 1})).toEqual(expected);
  expect(before.currentRegion(sheetId, {row: 8, col: 8})).toBeNull();
  await runtime.execute({kind: "cells.format", sheetId, writes: [{row: 4, col: 1, format: {bold: true}}]});
  expect(runtime.snapshot().currentRegion(sheetId, {row: 2, col: 1})).toEqual(expected);
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 4, col: 1, input: "new"}]});
  expect(runtime.snapshot().currentRegion(sheetId, {row: 2, col: 1})?.end.row).toBe(4);
  expect(before.currentRegion(sheetId, {row: 2, col: 1})).toEqual(expected);
  expect(Object.isFrozen(before.currentRegion(sheetId, {row: 2, col: 1})?.start)).toBe(true);
});

it("includes generated spill content and budgets repeated boundary scans", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: FORMULA_FUNCTION_PACKS}, () => {});
  await runtime.execute({kind: "cells.write", sheetId, writes: [{row: 1, col: 1, input: "=SEQUENCE(3,2)"}]});
  expect(runtime.snapshot().currentRegion(sheetId, {row: 2, col: 2})).toEqual({start: {row: 1, col: 1}, end: {row: 3, col: 2}});
  const limited = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxCellReads: 1}}, () => {});
  const before = limited.snapshot();
  expect(() => before.currentRegion(sheetId, {row: 5, col: 5})).toThrow("maxCellReads");
  expect(limited.snapshot()).toBe(before);
  expect(() => before.currentRegion(sheetId, {row: 10, col: 0})).toThrow("outside");
});
