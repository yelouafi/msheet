import { MIN_ROW_HEIGHT } from "@msheet/core/spreadsheet-defaults";
import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

export interface DimensionWrite {readonly index: number; readonly size: number | null}

/** Sparse dimension overrides; null restores the default. This capability owns
 * one axis map and cannot change grid contents, visibility, or calculation. */
export function prepareSheetDimensions(current: Readonly<Record<number, number>>, count: number, axis: "row" | "column",
  writes: readonly DimensionWrite[], budget: CalculationBudget) {
  if (axis !== "row" && axis !== "column") throw new TypeError("Invalid worksheet dimension axis.");
  if (!Array.isArray(writes)) throw new TypeError("Expected dimension writes.");
  const pending = new Map<number, number | null>();
  for (const write of writes) {
    budget.charge("maxMaterializedCells", 1);
    if (!write || !Number.isSafeInteger(write.index) || write.index < 0 || write.index >= count
      || (write.size !== null && (typeof write.size !== "number" || !Number.isFinite(write.size) || write.size > Number.MAX_SAFE_INTEGER)))
      throw new TypeError("Dimensions require an in-grid index and a finite size or null.");
    pending.set(write.index, write.size === null ? null : Math.max(axis === "row" ? MIN_ROW_HEIGHT : 30, write.size));
  }
  const next = {...current};
  let changed = false;
  for (const [index, size] of pending) {
    if (size === null) {
      if (Object.hasOwn(next, index)) { delete next[index]; changed = true; }
    } else if (next[index] !== size) {next[index] = size; changed = true;}
  }
  return changed ? ownData(next) : current;
}
