import type { RectBounds } from "@msheet/core/bounds";
import type { Immutable } from "./owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

/** Validate one row bijection shared by every transaction participant. The map
 * is private preparation data, never part of a published workbook snapshot. */
export function prepareRowDestinations(bounds: Immutable<RectBounds>, sourceRows: readonly number[], budget: CalculationBudget): ReadonlyMap<number, number> {
  const {topLeft, bottomRight} = bounds;
  if (![topLeft.row, topLeft.col, bottomRight.row, bottomRight.col].every(value => Number.isSafeInteger(value) && value >= 0 && value < Number.MAX_SAFE_INTEGER)
    || bottomRight.row < topLeft.row || bottomRight.col < topLeft.col || !Array.isArray(sourceRows) || sourceRows.length !== bottomRight.row - topLeft.row + 1)
    throw new TypeError("Invalid row permutation bounds or size.");
  budget.charge("maxMaterializedCells", sourceRows.length);
  const destinations = new Map<number, number>();
  for (const [index, row] of sourceRows.entries()) {
    if (!Number.isSafeInteger(row) || row < topLeft.row || row > bottomRight.row || destinations.has(row)) throw new TypeError("Row order must be a bijection over the selected rows.");
    destinations.set(row, topLeft.row + index);
  }
  return destinations;
}
