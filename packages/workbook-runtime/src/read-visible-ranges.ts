import type { CellRange, WorksheetOutlineGroup } from "@msheet/core/types";
import { ownData, type Immutable } from "./internal/owned-data";
import type { CalculationBudget } from "./model/calculation-limits";

type Interval = {start: number; end: number};
/** Work scales with visibility metadata and output rectangles, never grid area. */
export function readVisibleRanges(input: {
  hiddenRows?: Readonly<Record<number, boolean>>; filteredRows?: Readonly<Record<number, boolean>>;
  hiddenColumns?: Readonly<Record<number, boolean>>;
  rowGroups?: readonly Immutable<WorksheetOutlineGroup>[]; columnGroups?: readonly Immutable<WorksheetOutlineGroup>[];
}, ranges: readonly Immutable<CellRange>[], budget: CalculationBudget): readonly Immutable<CellRange>[] {
  const step = () => budget.charge("maxExpressionSteps", 1);
  const collect = (maps: readonly (Readonly<Record<number, boolean>> | undefined)[], groups: readonly Immutable<WorksheetOutlineGroup>[] = []) => {
    const intervals: Interval[] = [];
    const push = (start: number, end: number) => {budget.charge("maxMaterializedCells", 1); intervals.push({start, end});};
    for (const map of maps) for (const key in map) {step(); if (Object.hasOwn(map, key) && map[Number(key)]) push(Number(key), Number(key));}
    for (const group of groups) {step(); if (group.collapsed) push(group.start, group.end);}
    intervals.sort((a, b) => {step(); return a.start - b.start || a.end - b.end;});
    return intervals;
  };
  const rows = collect([input.hiddenRows, input.filteredRows], input.rowGroups);
  const columns = collect([input.hiddenColumns], input.columnGroups);
  const visible = (start: number, end: number, hidden: readonly Interval[]) => {
    const result: Interval[] = [];
    const push = (start: number, end: number) => {budget.charge("maxMaterializedCells", 1); result.push({start, end});};
    let cursor = start;
    for (const interval of hidden) {
      step(); if (interval.end < cursor) continue; if (interval.start > end) break;
      if (interval.start > cursor) push(cursor, interval.start - 1);
      cursor = Math.max(cursor, interval.end + 1); if (cursor > end) break;
    }
    if (cursor <= end) push(cursor, end);
    return result;
  };
  const result: CellRange[] = [];
  for (const range of ranges) {
    step();
    const rowRuns = visible(Math.min(range.start.row, range.end.row), Math.max(range.start.row, range.end.row), rows);
    const columnRuns = visible(Math.min(range.start.col, range.end.col), Math.max(range.start.col, range.end.col), columns);
    for (const row of rowRuns) for (const col of columnRuns) {
      budget.charge("maxMaterializedCells", 1);
      result.push({start: {row: row.start, col: col.start}, end: {row: row.end, col: col.end}});
    }
  }
  return ownData(result);
}
