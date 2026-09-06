import { expect, it } from "vitest";
import type { MergeRegion } from "@msheet/core/types";
import { prepareCellMerges } from "../features/cell-merges";
import { CalculationLimitError, createCalculationBudget, resolveCalculationLimits } from "../model/calculation-limits";

// Instrument catalog reads to ensure rejected work never eagerly reads the
// entire catalog. Production catalogs are owned immutable data records.
function catalog() {
  const reads: number[] = [], merges: Record<string, MergeRegion> = Object.create(null);
  for (let row = 0; row < 5; row++) Object.defineProperty(merges, `${row}:0`, {
    enumerable: true,
    get() { reads.push(row); return {start: {row, col: 0}, end: {row, col: 1}}; },
  });
  return {reads, input: {cells: null, calculated: null, merges, blocked: [], grid: {rows: 10, cols: 10}}};
}
const range = {start: {row: 7, col: 0}, end: {row: 7, col: 1}};

it("stops merge overlap and unmerge scans before reading entries beyond their budgets", () => {
  for (const kind of ["cells.merge", "cells.unmerge"] as const) {
    const {reads, input} = catalog();
    const budget = createCalculationBudget(resolveCalculationLimits({maxDependencyEdges: 1, maxCellReads: 1}));
    expect(() => prepareCellMerges(input, {kind, range, mode: "all", coveredContent: "reject"}, budget)).toThrow(CalculationLimitError);
    expect(reads).toEqual([0]);
  }
});

it("stops copying a changed catalog at its materialization budget", () => {
  const {reads, input} = catalog();
  const budget = createCalculationBudget(resolveCalculationLimits({maxMaterializedCells: 1}));
  expect(() => prepareCellMerges(input, {
    kind: "cells.unmerge", range: {start: {row: 0, col: 0}, end: {row: 0, col: 0}},
  }, budget)).toThrow(CalculationLimitError);
  expect(reads).toEqual([0, 0]); // Intersection read, then the single affordable copy.
  expect(Object.keys(input.merges)).toHaveLength(5);
});
