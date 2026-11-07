import {axisBaseAt} from "./authored-format-base";
import type { AxisFormatRun, SelectionRange } from "@msheet/core/types";
import { storedCells } from "../internal/cell-store";
import type { Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { AuthoredCell, AuthoredSheet } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";

/** Require editable coverage of every source cell, including default-locked
 * blanks. Open ranges, axis runs and record overrides combine without enumeration. */
export function checkEditableRangeProtection(sheet: Immutable<Pick<AuthoredSheet, "protection" | "cells" | "rowFormats" | "columnFormats">>,
  band: Immutable<SelectionRange>, budget: CalculationBudget): CommandRejection | undefined {
  const protection = sheet.protection;
  if (!protection) return undefined;
  const denied = (): CommandRejection => ({status: "rejected", code: "worksheetProtected", message: "Worksheet protection does not permit editing the complete affected range."});
  const unlocked: SelectionRange[] = [];
  const add = (range: Immutable<SelectionRange>) => {
    budget.charge("maxDependencyEdges", 1);
    const start = {row: Math.max(band.start.row, Math.min(range.start.row, range.end.row)), col: Math.max(band.start.col, Math.min(range.start.col, range.end.col))};
    const end = {row: Math.min(band.end.row, Math.max(range.start.row, range.end.row)), col: Math.min(band.end.col, Math.max(range.start.col, range.end.col))};
    if (start.row > end.row || start.col > end.col) return;
    budget.charge("maxMaterializedCells", 1); unlocked.push({start, end});
  };
  for (const group of protection.editableRanges ?? []) {
    budget.charge("maxCellReads", 1);
    if (group.access.kind === "open") for (const range of group.ranges) add(range);
  }
  // Prefix lengths on sorted non-overlapping runs let each open rectangle
  // query axis coverage without rescanning the catalogs. Row formats replace
  // columns as a whole, including default-locked row formats.
  const coverage = (runs: readonly Immutable<AxisFormatRun>[], unlockedOnly: boolean) => {
    const indexed: {start: number; end: number; total: bigint}[] = [];
    let total = 0n;
    for (const run of runs) {
      budget.charge("maxCellReads", 1);
      if (unlockedOnly && run.format.locked !== false) continue;
      total += BigInt(run.end - run.start + 1);
      budget.charge("maxMaterializedCells", 1);
      indexed.push({start: run.start, end: run.end, total});
    }
    const through = (index: number) => {
      let low = 0, high = indexed.length;
      while (low < high) {
        budget.charge("maxExpressionSteps", 1);
        const mid = (low + high) >>> 1;
        if (indexed[mid].start <= index) low = mid + 1;
        else high = mid;
      }
      if (low === 0) return 0n;
      const run = indexed[low - 1];
      return run.total - BigInt(Math.max(0, run.end - index));
    };
    return (first: number, last: number) => through(last) - through(first - 1);
  };
  const rowCoverage = coverage(sheet.rowFormats ?? [], false);
  const unlockedRows = coverage(sheet.rowFormats ?? [], true);
  const unlockedColumns = coverage(sheet.columnFormats ?? [], true);
  const axisArea = (range: Immutable<SelectionRange>) => {
    const rows = BigInt(range.end.row - range.start.row + 1);
    return unlockedRows(range.start.row, range.end.row) * BigInt(range.end.col - range.start.col + 1)
      + (rows - rowCoverage(range.start.row, range.end.row)) * unlockedColumns(range.start.col, range.end.col);
  };
  const open = unionRuleRanges(unlocked, budget);
  const contains = (range: Immutable<SelectionRange>, row: number, col: number) =>
    row >= range.start.row && row <= range.end.row && col >= range.start.col && col <= range.end.col;
  let area = axisArea(band);
  for (const range of open) area += BigInt(range.end.row - range.start.row + 1) * BigInt(range.end.col - range.start.col + 1) - axisArea(range);
  for (const [row, col, cell] of storedCells<AuthoredCell>(sheet.cells)) {
    budget.charge("maxCellReads", 1);
    if (!contains(band, row, col) || cell.format === undefined) continue;
    const inOpen = open.some(range => {budget.charge("maxDependencyEdges", 1); return contains(range, row, col);});
    if (inOpen) continue;
    const inAxis = axisBaseAt(sheet, row, col)?.locked === false;
    if (cell.format.locked === false) {if (!inAxis) area++;}
    else if (inAxis) area--;
  }
  const required = BigInt(band.end.row - band.start.row + 1) * BigInt(band.end.col - band.start.col + 1);
  return area === required ? undefined : denied();
}
