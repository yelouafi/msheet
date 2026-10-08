import type { SelectionRange } from "@msheet/core/types";
import { storedCells } from "../internal/cell-store";
import type { Immutable } from "../internal/owned-data";
import { unionRuleRanges } from "../internal/row-range-permutation";
import type { AuthoredCell, AuthoredSheet } from "../model/workbook";
import type { CalculationBudget } from "../model/calculation-limits";
import type { CommandRejection } from "../command-rejection";

/** Require editable coverage of every source cell, including default-locked
 * blanks. Open ranges and unlocked stored cells combine without enumeration. */
export function checkEditableRangeProtection(sheet: Immutable<Pick<AuthoredSheet, "protection" | "cells">>,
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
  for (const [row, col, cell] of storedCells<AuthoredCell>(sheet.cells)) {
    budget.charge("maxCellReads", 1);
    if (cell.format?.locked === false) add({start: {row, col}, end: {row, col}});
  }
  let area = 0n;
  for (const range of unionRuleRanges(unlocked, budget)) area += BigInt(range.end.row - range.start.row + 1) * BigInt(range.end.col - range.start.col + 1);
  const required = BigInt(band.end.row - band.start.row + 1) * BigInt(band.end.col - band.start.col + 1);
  return area === required ? undefined : denied();
}
