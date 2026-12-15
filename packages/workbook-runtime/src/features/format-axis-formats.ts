import {axisFormatKey, buildColumnFormatRuns, buildRowFormatRuns} from "@msheet/core/axis-formats";
import {MAX_COLS, MAX_ROWS, packCellKey, type CellKey} from "@msheet/core/cell-address";
import {mergeCellFormats} from "@msheet/core/cell-format";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import type {AxisFormatRun, CellCoord, CellFormat, CellRange} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
import {equalData} from "../internal/equal-data";
import {storedCellsInRange} from "../internal/cell-store";
import type {CalculationBudget} from "../model/calculation-limits";
import {prepareAuthoredFormatPatch, type CellFormattingPatch} from "../model/authored-cell-format";
import type {AuthoredFormatSource} from "./authored-format-base";
import {touchesWholeAxes, type AxisInterval, type WholeAxisRanges} from "./whole-axis-ranges";
import {prepareRangeTargets} from "./range-targets";

type Run = Immutable<AxisFormatRun>;
type Source = AuthoredFormatSource & {readonly gridRows: number; readonly gridCols: number;
  readonly merges: Readonly<Record<string, Immutable<CellRange>>>};

/** Visit the union of sorted run and selection boundaries, including gaps.
 * No coordinate expansion: each boundary advances one of the two cursors. */
function sweep(runs: readonly Run[] | undefined, intervals: readonly AxisInterval[], size: number, budget: CalculationBudget,
  visit: (start: number, end: number, base: Immutable<CellFormat> | undefined, selected: boolean) => void) {
  let r = 0, i = 0, start = 0;
  while (start < size) {
    budget.charge("maxExpressionSteps", 1);
    const run = runs?.[r], interval = intervals[i];
    const covered = !!run && start >= run.start, selected = !!interval && start >= interval.start;
    const end = Math.min(size - 1, run ? covered ? run.end : run.start - 1 : size - 1,
      interval ? selected ? interval.end : interval.start - 1 : size - 1);
    visit(start, end, covered ? run.format : undefined, selected);
    start = end + 1;
    if (run && start > run.end) r++;
    if (interval && start > interval.end) i++;
  }
}

/** Excel's saved scheme: columns are patched directly; rows choose the format
 * with the largest total worksheet width and materialise only exceptions.
 * Every cell decision subsequently reads PRE and settles against POST. */
export function prepareFormatAxisFormats(source: Source, resolved: WholeAxisRanges, input: CellFormattingPatch, budget: CalculationBudget) {
  const patch = prepareAuthoredFormatPatch(input);
  let rowFormats = source.rowFormats, columnFormats = source.columnFormats;
  const candidates: CellCoord[] = [], seen = new Set<CellKey>();
  if (!Object.keys(patch).length) return {rowFormats, columnFormats, candidates};
  const grid = {rows: source.gridRows, cols: source.gridCols};
  // CAS cannot be represented by axis runs. Retain the existing finite-grid
  // materialisation for the entire patch, including other fields in it.
  if (patch.align === "centerAcrossSelection") {
    return {rowFormats, columnFormats, candidates: prepareRangeTargets(resolved.cellRanges, grid, budget, source.merges)};
  }
  const merged = (base: Immutable<CellFormat> | undefined) => mergeCellFormats(base, patch) ?? {};
  const add = (row: number, col: number) => {
    const key = packCellKey(row, col);
    if (!seen.has(key)) {seen.add(key); candidates.push({row, col});}
  };
  function rectangle(top: number, bottom: number, left: number, right: number) {
    budget.charge("maxMaterializedCells", (bottom - top + 1) * (right - left + 1));
    for (let row = top; row <= bottom; row++) for (let col = left; col <= right; col++) add(row, col);
  }
  function records(top: number, bottom: number, left: number, right: number) {
    for (const [row, col] of storedCellsInRange(source.cells, top, left, bottom, right)) {
      budget.charge("maxCellReads", 1); add(row, col);
    }
  }
  const columns = resolved.wholeSheet ? [{start: 0, end: MAX_COLS - 1}] : resolved.wholeColumns;
  if (columns.length) {
    const segments: Run[] = [];
    sweep(source.columnFormats, columns, MAX_COLS, budget, (start, end, base, selected) => {
      const format = selected ? merged(base) : base;
      if (format && Object.keys(format).length) segments.push({start, end, format});
    });
    const built = buildColumnFormatRuns(segments);
    columnFormats = equalData(source.columnFormats, built) ? source.columnFormats : built;
  }
  if (resolved.wholeSheet) {
    const segments: Run[] = [];
    for (const run of source.rowFormats ?? []) {
      budget.charge("maxExpressionSteps", 1);
      const format = merged(run.format);
      if (Object.keys(format).length || columnFormats) segments.push({...run, format});
    }
    const built = buildRowFormatRuns(segments);
    rowFormats = equalData(source.rowFormats, built) ? source.rowFormats : built;
    records(0, MAX_ROWS - 1, 0, MAX_COLS - 1);
  } else if (resolved.wholeRows.length || columns.length) {
    let dominant: Immutable<CellFormat> | undefined;
    let exceptions: Run[] = [];
    function chooseDominant() {
      const groups = new Map<string, {format: Immutable<CellFormat>; width: number}>(), desired: Run[] = [];
      sweep(source.columnFormats, [], MAX_COLS, budget, (start, end, base) => {
        const format = merged(base), key = axisFormatKey(format), group = groups.get(key);
        if (group) group.width += end - start + 1;
        else groups.set(key, {format, width: end - start + 1});
        desired.push({start, end, format});
      });
      let width = -1, winner = "";
      // Map order is the first segment's column, so equal widths keep the leftmost.
      for (const [key, group] of groups) {
        budget.charge("maxExpressionSteps", 1);
        if (group.width > width) {width = group.width; winner = key; dominant = group.format;}
      }
      exceptions = desired.filter(segment => {budget.charge("maxExpressionSteps", 1); return axisFormatKey(segment.format) !== winner;});
    }
    const segments: Run[] = [];
    sweep(source.rowFormats, resolved.wholeRows, MAX_ROWS, budget, (start, end, base, selected) => {
      if (selected) {
        if (base === undefined && dominant === undefined) chooseDominant();
        const format = base === undefined ? dominant! : merged(base);
        if (Object.keys(format).length || columnFormats) segments.push({start, end, format});
        if (base === undefined) for (const exception of exceptions) {
          budget.charge("maxExpressionSteps", 1); rectangle(start, end, exception.start, exception.end);
        }
      } else {
        if (base !== undefined) {
          segments.push({start, end, format: base});
          if (axisFormatKey(merged(base)) !== axisFormatKey(base)) for (const interval of columns) {
            budget.charge("maxExpressionSteps", 1); rectangle(start, end, interval.start, interval.end);
          }
        }
      }
    });
    const built = buildRowFormatRuns(segments);
    rowFormats = equalData(source.rowFormats, built) ? source.rowFormats : built;
    for (const interval of columns) {budget.charge("maxExpressionSteps", 1); records(0, MAX_ROWS - 1, interval.start, interval.end);}
    for (const interval of resolved.wholeRows) {budget.charge("maxExpressionSteps", 1); records(interval.start, interval.end, 0, MAX_COLS - 1);}
  }
  const merges = Object.values(source.merges).map(range => {budget.charge("maxExpressionSteps", 1); return normalizeBounds(range);});
  const anchored: CellCoord[] = [], anchors = new Set<CellKey>();
  function anchor(target: CellCoord) {
    for (const merge of merges) {
      budget.charge("maxExpressionSteps", 1);
      if (isCoordInBounds(merge, target)) {target = merge.topLeft; break;}
    }
    const key = packCellKey(target.row, target.col);
    if (!anchors.has(key)) {anchors.add(key); anchored.push(target);}
  }
  for (const target of candidates) anchor(target);
  for (const merge of merges) {
    if (touchesWholeAxes(resolved, merge, budget)) anchor(merge.topLeft);
  }
  for (const target of prepareRangeTargets(resolved.partialRanges, grid, budget, source.merges)) anchor(target);
  return {rowFormats, columnFormats, candidates: anchored};
}
