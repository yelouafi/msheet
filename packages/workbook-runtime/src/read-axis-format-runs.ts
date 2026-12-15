import {axisFormatsEqual, findAxisFormat} from "@msheet/core/axis-formats";
import type {ColorSpec, ColorTheme} from "@msheet/core/colors";
import type {CellRange, ResolvedCellFormat} from "@msheet/core/types";
import {recordMasksAxisFormat, type AuthoredFormatSource} from "./features/authored-format-base";
import {storedCellsInRange} from "./internal/cell-store";
import {ownData, type Immutable} from "./internal/owned-data";
import type {CalculationBudget} from "./model/calculation-limits";
import {concreteEffectiveFormat, resolveCellFormat} from "./model/resolved-format";

export interface WorkbookAxisFormatRun {
  readonly row: number;
  readonly startCol: number;
  readonly endCol: number;
  readonly format: Immutable<ResolvedCellFormat>;
}

/** Sparse R1 inheritance over a union of rectangles. Row bands avoid duplicate
 * title coverage; each row inspects column runs and authored records, never cells. */
export function readAxisFormatRuns(source: AuthoredFormatSource, ranges: readonly Immutable<CellRange>[], maxRuns: number,
  budget: CalculationBudget, theme?: ColorTheme, defaultText?: ColorSpec): {readonly runs: readonly WorkbookAxisFormatRun[]; readonly exceeded: boolean} {
  const charge = () => budget.charge("maxExpressionSteps", 1);
  const rectangles = ranges.map(range => {
    charge();
    return {top: Math.min(range.start.row, range.end.row), bottom: Math.max(range.start.row, range.end.row),
      left: Math.min(range.start.col, range.end.col), right: Math.max(range.start.col, range.end.col)};
  });
  const rowFormats = source.rowFormats ?? [], columnFormats = source.columnFormats ?? [];
  const intersects = rectangles.some(rect => rowFormats.some(run => {charge(); return run.start <= rect.bottom && run.end >= rect.top;})
    || columnFormats.some(run => {charge(); return run.start <= rect.right && run.end >= rect.left;}));
  if (!intersects) return ownData({runs: [], exceeded: false});
  const edges = [...new Set(rectangles.flatMap(rect => [rect.top, rect.bottom + 1]))].sort((a, b) => a - b);
  const runs: WorkbookAxisFormatRun[] = [];
  for (let band = 0; band < edges.length - 1; band++) {
    charge();
    const top = edges[band], bottom = edges[band + 1] - 1;
    const intervals: {left: number; right: number}[] = [];
    for (const rect of rectangles.filter(rect => rect.top <= top && rect.bottom >= top).sort((a, b) => a.left - b.left)) {
      charge();
      const previous = intervals.at(-1);
      if (previous && rect.left <= previous.right + 1) previous.right = Math.max(previous.right, rect.right);
      else intervals.push({left: rect.left, right: rect.right});
    }
    if (!intervals.length) continue;
    for (let row = top; row <= bottom; row++) {
      charge();
      const rowFormat = findAxisFormat(rowFormats, row);
      // Read only the current row: overflow must return before inspecting any
      // later row's records, even when the requested band is very large.
      const masks: number[] = [];
      for (const interval of intervals) {
        for (const [, col, record] of storedCellsInRange(source.cells, row, interval.left, row, interval.right, charge)) {
          if (recordMasksAxisFormat(record)) masks.push(col);
        }
      }
      masks.sort((a, b) => a - b);
      let maskIndex = 0;
      for (const interval of intervals) {
        const segments = rowFormat ? [{start: interval.left, end: interval.right, format: rowFormat}]
          : columnFormats.flatMap(run => {
            charge();
            const start = Math.max(interval.left, run.start), end = Math.min(interval.right, run.end);
            return start <= end ? [{start, end, format: run.format}] : [];
          });
        if (!segments.length) continue;
        for (const segment of segments) {
          charge();
          const format = resolveCellFormat(segment.format, theme, defaultText)!;
          const emit = (startCol: number, endCol: number) => {
            if (startCol > endCol) return true;
            const previous = runs.at(-1);
            if (previous?.row === row && previous.endCol + 1 === startCol && axisFormatsEqual(
              concreteEffectiveFormat({format: previous.format, textColorAutomatic: false})!,
              concreteEffectiveFormat({format, textColorAutomatic: false})!)) {
              runs[runs.length - 1] = {...previous, endCol}; return true;
            }
            if (runs.length >= maxRuns) return false;
            budget.charge("maxMaterializedCells", 1);
            runs.push({row, startCol, endCol, format}); return true;
          };
          let start = segment.start;
          while (maskIndex < masks.length && masks[maskIndex] < start) maskIndex++;
          while (maskIndex < masks.length && masks[maskIndex] <= segment.end) {
            const col = masks[maskIndex++];
            if (!emit(start, col - 1)) return ownData({runs, exceeded: true});
            start = col + 1;
          }
          if (!emit(start, segment.end)) return ownData({runs, exceeded: true});
        }
      }
    }
  }
  return ownData({runs, exceeded: false});
}
