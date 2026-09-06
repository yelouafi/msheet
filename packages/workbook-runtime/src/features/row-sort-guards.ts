import { doBoundsIntersect, normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type { SpreadsheetTable } from "@msheet/core/types";
import { storedCellsInRange, type CellStore } from "../internal/cell-store";
import type { Immutable } from "../internal/owned-data";
import type { AuthoredSheet, CalculatedCell } from "../model/workbook";
import type { GeneratedSheet } from "../model/generated-sheet";
import type { CalculationBudget } from "../model/calculation-limits";
import { validateTableRowPermutation } from "./row-table-permutation";

/** Validate exact body geometry before reading sort keys or staging row writes.
 * Generated blank cells are protected by full footprints, not sparse values. */
export function validateRowSortRegion(input: {
  readonly sheet: Immutable<Pick<AuthoredSheet, "id" | "gridRows" | "gridCols" | "merges">>;
  readonly calculated: CellStore<CalculatedCell>;
  readonly generated?: Immutable<GeneratedSheet>;
  readonly tables: readonly Immutable<SpreadsheetTable>[];
}, bounds: Immutable<RectBounds>, budget: CalculationBudget) {
  const {topLeft, bottomRight} = bounds;
  if (![topLeft.row, topLeft.col, bottomRight.row, bottomRight.col].every(value => Number.isSafeInteger(value) && value >= 0)
    || topLeft.row > bottomRight.row || topLeft.col > bottomRight.col
    || bottomRight.row >= input.sheet.gridRows || bottomRight.col >= input.sheet.gridCols) throw new TypeError("Sort body must be inside the worksheet.");
  for (const range of Object.values(input.sheet.merges)) {
    budget.charge("maxCellReads", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(range))) throw new TypeError("Sort body intersects merged cells.");
  }
  for (const region of input.generated?.regions ?? []) {
    budget.charge("maxCellReads", 1);
    if (doBoundsIntersect(bounds, normalizeBounds(region.range))) throw new TypeError("Sort body intersects a generated Pivot result.");
  }
  for (const [, , cell] of storedCellsInRange(input.calculated, topLeft.row, topLeft.col, bottomRight.row, bottomRight.col)) {
    budget.charge("maxCellReads", 1);
    if (cell.spill) throw new TypeError("Sort body intersects a spilled array.");
  }
  for (const table of input.tables) {
    budget.charge("maxCellReads", 1);
    if (table.sheetId === input.sheet.id) validateTableRowPermutation(table, bounds);
  }
}
