import type {AxisFormatRun, CellRange} from "@msheet/core/types";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CapturedRangeCopySource} from "../range-copy-source";
export interface CapturedAxisFormats {
  readonly rowFormats?: readonly Immutable<AxisFormatRun>[];
  readonly columnFormats?: readonly Immutable<AxisFormatRun>[];
}
/** Selected format context, not a transfer of worksheet axis ownership. */
export function captureAxisFormats(source: CapturedAxisFormats, range: Immutable<CellRange>, budget: CalculationBudget): CapturedAxisFormats | undefined {
  const clip = (runs: readonly Immutable<AxisFormatRun>[] | undefined, start: number, end: number) => {
    const result: Immutable<AxisFormatRun>[] = [];
    for (const run of runs ?? []) {
      budget.charge("maxExpressionSteps", 1);
      if (run.end < start || run.start > end) continue;
      budget.charge("maxMaterializedCells", 1);
      result.push({...run, start: Math.max(start, run.start) - start, end: Math.min(end, run.end) - start});
    }
    return result.length ? result : undefined;
  };
  const rowFormats = clip(source.rowFormats, range.start.row, range.end.row), columnFormats = clip(source.columnFormats, range.start.col, range.end.col);
  return rowFormats || columnFormats ? {...(rowFormats ? {rowFormats} : {}), ...(columnFormats ? {columnFormats} : {})} : undefined;
}
/** Restore only the coordinate frame used by authored-format readers. */
export function restoreAxisFormatCoordinates(axes: CapturedAxisFormats | undefined, start: CellRange["start"]) {
  const shift = (runs: readonly Immutable<AxisFormatRun>[] | undefined, start: number) => runs?.map(run => ({...run, start: run.start + start, end: run.end + start}));
  return {rowFormats: shift(axes?.rowFormats, start.row), columnFormats: shift(axes?.columnFormats, start.col)};
}

export function capturedFormatSource(source: CapturedRangeCopySource) {
  return {...source.sheet, ...restoreAxisFormatCoordinates(source.axisFormats, source.range.start)};
}
