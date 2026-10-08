import {expect, it} from "vitest";
import {createWorkbookRuntime} from "../index";
import {FORMULA_FUNCTION_PACK as aggregates} from "@msheet/formula-pack-aggregates";
it("reads contiguous calculated numbers and retains localized formula settings", async () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, formulaFunctionPacks: [aggregates]}, () => {});
  await runtime.execute({kind: "cells.write", sheetId: "sheet-1", writes: [
    {row: 0, col: 2, input: "text"}, {row: 1, col: 2, input: "1"}, {row: 2, col: 2, input: "=SUM(1,2)"},
    {row: 3, col: 0, input: "TRUE"}, {row: 3, col: 1, input: "4"}]});
  const before = runtime.snapshot();
  expect(before.adjacentNumericRanges("sheet-1", {row: 3, col: 2})).toEqual({
    column: {start: {row: 1, col: 2}, end: {row: 2, col: 2}}, row: {start: {row: 3, col: 1}, end: {row: 3, col: 1}}});
  const runs = before.adjacentNumericRanges("sheet-1", {row: 3, col: 2});
  expect(Object.isFrozen(runs)).toBe(true); expect(Object.isFrozen(runs.column?.start)).toBe(true);
  expect(() => { (runs.column!.start as {row: number}).row = 9; }).toThrow();
  expect(before.adjacentNumericRanges("sheet-1", {row: 3, col: 2})).toEqual(runs);
  expect(before.adjacentNumericRanges("sheet-1", {row: 0, col: 0})).toEqual({column: null, row: null});
  await runtime.execute({kind: "workbook.setSettings", settings: {locale: "fr-FR", functionLanguage: "fr", decimalSeparator: ",", thousandsSeparator: " "}});
  expect(runtime.snapshot().localizeFormula("=SUM(1.5,2)")).toBe("=SOMME(1,5;2)");
  expect(before.localizeFormula("=SUM(1.5,2)")).toBe("=SUM(1.5,2)");
});
it("shares a read budget across both directions and validates target coordinates", () => {
  const runtime = createWorkbookRuntime({rows: 10, cols: 10, calculationLimits: {maxCellReads: 1}}, () => {}), snapshot = runtime.snapshot();
  expect(() => snapshot.adjacentNumericRanges("sheet-1", {row: 1, col: 1})).toThrow("maxCellReads");
  expect(() => snapshot.adjacentNumericRanges("sheet-1", {row: 10, col: 1})).toThrow();
  expect(runtime.snapshot()).toBe(snapshot);
});
