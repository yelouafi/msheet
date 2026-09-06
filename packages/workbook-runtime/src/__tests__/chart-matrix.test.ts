import { expect, it } from "vitest";
import { ErrorType } from "@msheet/core/errors";
import { assembleChartMatrix as assemble, type ChartMatrixCell } from "../features/assemble-chart-matrix";
import { createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";
import type { StoredValue } from "../model/value";
const budget = (limits = {}) => createCalculationBudget(resolveCalculationLimits(limits));
const cell = (row: number, col: number, input: string | number | boolean | null, sheetId = "s"): ChartMatrixCell => ({
  sheetId, row, col, cell: input === null ? null : {input: String(input), value: typeof input === "number" ? {kind: "number", value: input} : input},
});
const matrix = (rows: (string | number | boolean | null)[][]) => rows.map((row, r) => row.map((value, c) => cell(r, c, value)));

it("assembles columns with exact discontinuous cross-sheet positions and retained blanks", () => {
  const source = [matrix([["Category", "Amount"]])[0], [cell(3, 0, "First"), cell(3, 4, 12)],
    [cell(8, 0, "Second", "other"), cell(8, 4, null, "other")], [cell(3, 0, "Again"), cell(3, 4, 12)]];
  const result = assemble(source, "columns", undefined, budget())!;
  expect(result.categories.map(label => label.text)).toEqual(["First", "Second", "Again"]);
  expect(result).toMatchObject({hasCategoryLabels: true, hasSeriesLabels: true});
  expect(result.series[0]).toMatchObject({name: "Amount", sourceIndex: 0});
  expect(result.series[0].values.map(p => [p.index, p.sheetId, p.row, p.col, p.numericValue]))
    .toEqual([[0, "s", 3, 4, 12], [1, "other", 8, 4, null], [2, "s", 3, 4, 12]]);
  source[1][1] = cell(3, 4, 999);
  expect(result.series[0].values[0].numericValue).toBe(12);
  expect(Object.isFrozen(result.series[0].values[0])).toBe(true);
});

it("uses row orientation and explicit headerless-table semantics", () => {
  const source = matrix([["", "Jan", "Feb"], ["Sales", 10, 20], ["Costs", 3, 4]]);
  const result = assemble(source, "rows", undefined, budget())!;
  expect(result.categories.map(label => label.text)).toEqual(["Jan", "Feb"]);
  expect(result.series.map(s => [s.name, s.values.map(v => v.numericValue)])).toEqual([["Sales", [10, 20]], ["Costs", [3, 4]]]);
  const rows = assemble(matrix([["Sales", 10, 20], ["Costs", 3, 4]]), "rows", false, budget())!;
  expect(rows.categories.map(label => label.text)).toEqual(["1", "2"]);
  expect(rows.series.map(s => s.name)).toEqual(["Sales", "Costs"]);
  const columns = assemble(matrix([["Jan", 10], ["Feb", 20]]), "columns", false, budget())!;
  expect(columns.series[0].name).toBe("Series B");
  expect(columns.series[0].values.map(v => v.numericValue)).toEqual([10, 20]);
});

it("handles single-axis sources and header-only tables without invented samples", () => {
  expect(assemble(matrix([[1, 2]]), "columns", undefined, budget())!.series.map(s => s.values[0].numericValue)).toEqual([1, 2]);
  expect(assemble(matrix([["Amount"], [1], [2]]), "columns", undefined, budget())!.series[0].values.map(v => v.numericValue)).toEqual([1, 2]);
  expect(assemble(matrix([["Amount"]]), "columns", true, budget())).toBeNull();
  expect(assemble([], "rows", undefined, budget())).toBeNull();
  expect(() => assemble(matrix([[1, 2], [3]]), "rows", undefined, budget())).toThrow("rectangular");
});

it("resolves label values and ensures suffixes cannot collide with authored names", () => {
  const result = assemble(matrix([["", "A", "A", "A 2", "A", true, 12], ["Data", 1, 2, 3, 4, 5, 6]]), "columns", undefined, budget())!;
  expect(result.series.map(s => s.name)).toEqual(["A", "A 2", "A 2 2", "A 3", "TRUE", "12"]);
  const error: StoredValue = {kind: "error", type: ErrorType.REF};
  const source = [[cell(0, 0, "Header")], [{sheetId: "s", row: 1, col: 0, cell: {input: "=#REF!", value: error}}]];
  expect(assemble(source, "columns", undefined, budget())!.series[0].values[0].numericValue).toBeNull();
});

it("accounts for matrix traversal, output allocation, and label work", () => {
  const source = matrix([["", "Long header"], ["First", 10], ["Second", 20]]);
  for (const limits of [{maxMaterializedCells: 5}, {maxCellReads: 1}, {maxExpressionSteps: 2}]) {
    expect(() => assemble(source, "columns", undefined, budget(limits))).toThrow("Calculation limit");
  }
});
