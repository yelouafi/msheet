import {buildRowFormatRuns, buildColumnFormatRuns} from "@msheet/core/axis-formats";
import type {AxisFormatRun, CellCoord} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {AuthoredFormatSource} from "./authored-format-base";
import type {AxisInterval, WholeAxisRanges} from "./whole-axis-ranges";

/** Sweep sorted coverage, preserving explicit defaults outside the requested
 * rows. Candidate expansion is limited to outside-grid POST intersections. */
export function prepareClearAxisFormats(source: AuthoredFormatSource, ranges: WholeAxisRanges,
  grid: {readonly rows: number; readonly cols: number}, budget: CalculationBudget) {
  let removesProtection = false;
  const charge = () => budget.charge("maxExpressionSteps", 1);
  function clear(runs: readonly Immutable<AxisFormatRun>[] | undefined, intervals: readonly AxisInterval[], axis: "row" | "column", defaults: boolean) {
    if (!ranges.wholeSheet && !intervals.length) return runs;
    const segments: Immutable<AxisFormatRun>[] = [];
    let cursor = 0;
    for (const run of runs ?? []) {
      charge();
      while (cursor < intervals.length && intervals[cursor].end < run.start) {charge(); cursor++;}
      let start = run.start, index = cursor;
      while (!ranges.wholeSheet && index < intervals.length && intervals[index].start <= run.end) {
        charge(); const interval = intervals[index];
        if (start < interval.start) segments.push({...run, start, end: interval.start - 1});
        if (run.format.locked !== undefined || run.format.hiddenFormula !== undefined) removesProtection = true;
        start = Math.max(start, interval.end + 1);
        if (interval.end >= run.end) break;
        index++;
      }
      cursor = index;
      if (ranges.wholeSheet) {
        if (run.format.locked !== undefined || run.format.hiddenFormula !== undefined) removesProtection = true;
      } else if (start <= run.end) segments.push({...run, start});
    }
    const replacements = defaults && !ranges.wholeSheet ? intervals : [];
    if (replacements.length && columnFormats?.some(run => run.format.locked !== undefined || run.format.hiddenFormula !== undefined))
      removesProtection = true;
    const ordered: Immutable<AxisFormatRun>[] = [];
    let i = 0, j = 0;
    while (i < segments.length || j < replacements.length) {
      charge();
      if (j >= replacements.length || i < segments.length && segments[i].start < replacements[j].start) ordered.push(segments[i++]);
      else ordered.push({...replacements[j++], format: {}});
    }
    const result = (axis === "row" ? buildRowFormatRuns : buildColumnFormatRuns)(ordered);
    return equalData(runs, result) ? runs : result;
  }
  const columnFormats = clear(source.columnFormats, ranges.wholeColumns, "column", false);
  const rowFormats = clear(source.rowFormats, ranges.wholeRows, "row", !!columnFormats);
  // POST row coverage bounds the candidates; the cell metadata owner decides
  // whether each coordinate needs a record. These rectangles exclude the grid.
  const outsideGrid: CellCoord[] = [];
  function rectangle(top: number, bottom: number, left: number, right: number) {
    if (top > bottom || left > right) return;
    budget.charge("maxMaterializedCells", (bottom - top + 1) * (right - left + 1));
    for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) outsideGrid.push({row, col});
  }
  if (!ranges.wholeSheet) for (const run of rowFormats ?? []) {
    if (!Object.keys(run.format).length) continue;
    for (const interval of ranges.wholeColumns) {
      charge();
      rectangle(Math.max(run.start, grid.rows), run.end, interval.start, interval.end);
      rectangle(run.start, Math.min(run.end, grid.rows - 1), Math.max(interval.start, grid.cols), interval.end);
    }
  }
  return {rowFormats, columnFormats, removesProtection, outsideGrid};
}
