import { doBoundsIntersect, normalizeBounds } from "@msheet/core/bounds";
import { getSpreadsheetTableTotalRowIndex } from "@msheet/core/tables";
import type { SpreadsheetTable } from "@msheet/core/types";
import { storedCellsInRange, type CellStore } from "../internal/cell-store";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredCell, AuthoredSheet, CalculatedCell } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";
import type { CalculationBudget } from "../model/calculation-limits";

/** Ordinary cells can become table data. Overwriting an occupied totals
 * destination requires an explicit policy; generated/merged/spill ownership
 * cannot be overridden by that policy. This feature has no write authority. */
export function validateTableResizePlacement(previous: Immutable<SpreadsheetTable>, next: Immutable<SpreadsheetTable>,
  totalContentPolicy: "reject" | "replace", input: {
    readonly sheet: Immutable<Pick<AuthoredSheet, "id" | "gridRows" | "gridCols" | "cells" | "merges">>;
    readonly tables: readonly Immutable<SpreadsheetTable>[];
    readonly calculated: CellStore<CalculatedCell>;
    readonly generated?: Immutable<GeneratedSheet>;
  }, budget: CalculationBudget): void {
  if (totalContentPolicy !== "reject" && totalContentPolicy !== "replace") throw new TypeError("Expected a totals destination policy.");
  if (previous.id !== next.id || previous.sheetId !== next.sheetId || next.sheetId !== input.sheet.id) throw new TypeError("Resize must retain table and worksheet ownership.");
  const bounds = normalizeBounds(next.range);
  if (![bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || bounds.bottomRight.row >= input.sheet.gridRows || bounds.bottomRight.col >= input.sheet.gridCols) throw new TypeError("Table resize must remain inside the worksheet.");
  for (const table of input.tables) {
    budget.charge("maxCellReads", 1);
    if (table.id !== previous.id && table.sheetId === next.sheetId && doBoundsIntersect(bounds, normalizeBounds(table.range))) throw new TypeError("Resized table overlaps another table.");
  }
  for (const range of [...Object.values(input.sheet.merges), ...(input.generated?.regions ?? []).map(region => region.range)]) {
    budget.charge("maxCellReads", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(range))) throw new TypeError("Resized table overlaps merged or generated cells.");
  }
  for (const [, , cell] of storedCellsInRange(input.calculated, bounds.topLeft.row, bounds.topLeft.col, bounds.bottomRight.row, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (cell.spill) throw new TypeError("Resized table overlaps a spilled array.");
  }
  const oldTotal = getSpreadsheetTableTotalRowIndex(previous), newTotal = getSpreadsheetTableTotalRowIndex(next);
  if (newTotal === null || totalContentPolicy === "replace") return;
  const oldBounds = normalizeBounds(previous.range);
  for (const [, col, cell] of storedCellsInRange<AuthoredCell>(input.sheet.cells, newTotal, bounds.topLeft.col, newTotal, bounds.bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (newTotal === oldTotal && col >= oldBounds.topLeft.col && col <= oldBounds.bottomRight.col) continue;
    if (cell.content.kind === "formula" || cell.content.input !== "" || cell.content.value !== null) throw new TypeError("The new totals row contains authored content.");
  }
}
