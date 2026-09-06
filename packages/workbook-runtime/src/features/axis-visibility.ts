import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

export interface AxisVisibilityWrite {readonly index: number; readonly hidden: boolean}

/** One sparse axis map, with no workbook mutation or calculation authority. */
export function prepareAxisVisibility(current: Readonly<Record<number, boolean>>, count: number,
  writes: readonly AxisVisibilityWrite[], budget: CalculationBudget) {
  if (!Array.isArray(writes)) throw new TypeError("Expected axis visibility writes.");
  const pending = new Map<number, boolean>();
  for (const write of writes) {
    budget.charge("maxMaterializedCells", 1);
    if (!write || !Number.isSafeInteger(write.index) || write.index < 0 || write.index >= count || typeof write.hidden !== "boolean")
      throw new TypeError("Visibility requires an in-grid index and a boolean hidden flag.");
    pending.set(write.index, write.hidden);
  }
  const next = {...current};
  let changed = false;
  for (const [index, hidden] of pending) {
    if ((current[index] === true) === hidden) continue;
    changed = true;
    if (hidden) next[index] = true;
    else delete next[index];
  }
  return changed ? ownData(next) : current;
}
