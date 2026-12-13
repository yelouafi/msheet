import { ownData } from "../internal/owned-data";
import type { CalculationBudget } from "../model/calculation-limits";

export interface AxisVisibilityWrite {readonly index: number; readonly hidden: boolean}
export interface AxisVisibilityRange {readonly start: number; readonly end: number}

/** Range requests stay compact at the command boundary. Clearing visibility
 * visits only existing overrides; hiding charges each materialized index. */
export function prepareAxisRangeVisibility(current: Readonly<Record<number, boolean>>, count: number,
  ranges: readonly AxisVisibilityRange[], hidden: boolean, budget: CalculationBudget) {
  if (!Array.isArray(ranges) || typeof hidden !== "boolean") throw new TypeError("Expected visibility ranges and a hidden flag.");
  const merged = prepareAxisVisibilityRanges(count, ranges, budget);
  if (!merged.length) return current;
  let next: Record<number, boolean> | undefined;
  if (hidden) {
    for (const range of merged) for (let index = range.start; index <= range.end; index++) {
      budget.charge("maxExpressionSteps", 1);
      if (current[index] === true) continue;
      budget.charge("maxMaterializedCells", 1);
      (next ??= {...current})[index] = true;
    }
  } else {
    return clearAxisVisibilityRanges(current, merged, budget);
  }
  return next ? ownData(next) : current;
}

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

/** Shared sparse range normalization for manual flags and filter snapshots. */
export function prepareAxisVisibilityRanges(count: number, ranges: readonly AxisVisibilityRange[], budget: CalculationBudget) {
  const sorted: AxisVisibilityRange[] = [];
  for (const range of ranges) {
    budget.charge("maxMaterializedCells", 1);
    if (!range || !Number.isSafeInteger(range.start) || !Number.isSafeInteger(range.end)
      || range.start < 0 || range.end < range.start || range.end >= count) throw new TypeError("Visibility ranges must be ordered and inside the axis.");
    sorted.push(range);
  }
  sorted.sort((a, b) => {budget.charge("maxExpressionSteps", 1); return a.start - b.start || a.end - b.end;});
  const merged: {start: number; end: number}[] = [];
  for (const range of sorted) {
    const last = merged.at(-1);
    if (last && range.start <= last.end + 1) last.end = Math.max(last.end, range.end);
    else merged.push({...range});
  }
  return merged;
}
/** Clear a sparse map against already validated, sorted and merged intervals. */
export function clearAxisVisibilityRanges<T extends boolean>(current: Readonly<Record<number, T>>,
  merged: readonly AxisVisibilityRange[], budget: CalculationBudget, clearFalseEntries = false): Readonly<Record<number, T>> {
  let next: Record<number, T> | undefined;
  const contains = (index: number) => {
    let low = 0, high = merged.length;
    while (low < high) {
      budget.charge("maxExpressionSteps", 1);
      const middle = Math.floor((low + high) / 2), range = merged[middle];
      if (index < range.start) high = middle;
      else if (index > range.end) low = middle + 1;
      else return true;
    }
    return false;
  };
  for (const key of Object.keys(current)) {
    budget.charge("maxCellReads", 1);
    const index = Number(key);
    if ((clearFalseEntries || current[index]) && contains(index)) {budget.charge("maxMaterializedCells", 1); delete (next ??= {...current})[index];}
  }
  return next ? ownData(next) as Readonly<Record<number, T>> : current;
}
