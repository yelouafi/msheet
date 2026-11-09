import {storedCells, type CellStore} from "../internal/cell-store";
import {buildColumnFormatRuns, buildRowFormatRuns} from "@msheet/core/axis-formats";
import {MAX_COLS, MAX_ROWS} from "@msheet/core/cell-address";
import type {AxisFormatRun, CellRange} from "@msheet/core/types";
import type {RectBounds} from "@msheet/core/bounds";
import type {Immutable} from "../internal/owned-data";
import type {CalculationBudget} from "../model/calculation-limits";
import type {CapturedAxisFormats} from "./captured-axis-formats";
import {readRangeCopySource, readRangeCopySourceOrigin, type CapturedRangeCopySource, type WorkbookRangeCopySource} from "../range-copy-source";
import {axisSpans} from "./whole-axis-ranges";
import {equalData} from "../internal/equal-data";

export function replaceAxisFormatRuns(before: readonly Immutable<AxisFormatRun>[] | undefined, captured: readonly Immutable<AxisFormatRun>[] | undefined,
    from: number, through: number, to: number, rows: boolean, budget: CalculationBudget) {
  const end = to + through - from, segments: Immutable<AxisFormatRun>[] = [], tail: Immutable<AxisFormatRun>[] = [];
  for (const run of before ?? []) {
    budget.charge("maxExpressionSteps", 1);
    if (run.start < to) segments.push({...run, end: Math.min(run.end, to - 1)});
    if (run.end > end) tail.push({...run, start: Math.max(run.start, end + 1)});
  }
  for (const run of captured ?? []) {
    budget.charge("maxExpressionSteps", 1);
    segments.push({...run, start: run.start + to - from, end: run.end + to - from});
  }
  budget.charge("maxExpressionSteps", segments.length + tail.length);
  return (rows ? buildRowFormatRuns : buildColumnFormatRuns)([...segments, ...tail]);
}

/** Replace lane ownership from PRE, including gaps in the captured catalog. */
export function prepareWholeAxisTransfer(source: CapturedAxisFormats, target: CapturedAxisFormats,
  axis: NonNullable<WorkbookRangeCopySource["axis"]>, bounds: Immutable<RectBounds>, start: {row: number; col: number}, budget: CalculationBudget) {
  const sheet = axis === "sheet", spans = axisSpans(axis);
  const rowFormats = axis === "columns" ? target.rowFormats : replaceAxisFormatRuns(target.rowFormats, source.rowFormats,
    sheet ? 0 : bounds.topLeft.row, sheet ? MAX_ROWS - 1 : bounds.bottomRight.row, start.row, true, budget);
  const columnFormats = axis === "rows" ? target.columnFormats : replaceAxisFormatRuns(target.columnFormats, source.columnFormats,
    sheet ? 0 : bounds.topLeft.col, sheet ? MAX_COLS - 1 : bounds.bottomRight.col, start.col, false, budget);
  const blankBounds = {topLeft: bounds.topLeft, bottomRight: {
    row: spans.rows ? MAX_ROWS - 1 : bounds.bottomRight.row,
    col: spans.cols ? MAX_COLS - 1 : bounds.bottomRight.col}};
  const blankTarget = {topLeft: start, bottomRight: {row: start.row + blankBounds.bottomRight.row - bounds.topLeft.row,
    col: start.col + blankBounds.bottomRight.col - bounds.topLeft.col}};
  return {rowFormats, columnFormats, blankBounds, blankTarget};
}


/** Only proven local provenance can be a self paste. Recapture PRE through the
 * same sentinel decoder so comparison and preparation share expanded geometry. */
export function isUnchangedWholeAxisCapture(token: WorkbookRangeCopySource, origin: object | undefined,
  recapture: (range: Immutable<CellRange>) => WorkbookRangeCopySource, budget: CalculationBudget) {
  const captured = readRangeCopySource(token);
  if (!captured.axis || !origin || readRangeCopySourceOrigin(token) !== origin) return false;
  const spans = axisSpans(captured.axis);
  const range = {start: captured.range.start, end: {
    row: spans.rows ? MAX_ROWS - 1 : captured.range.end.row,
    col: spans.cols ? MAX_COLS - 1 : captured.range.end.col}};
  const current = readRangeCopySource(recapture(range));
  // Storage roots are opaque capabilities to equalData. Compare their sparse
  // logical payloads while retaining every other recaptured owner and geometry.
  const entries = <T>(store: CellStore<T>) => {
    const result = [];
    for (const entry of storedCells(store)) {
      budget.charge("maxCellReads", 1); budget.charge("maxMaterializedCells", 1); result.push(entry);
    }
    return result;
  };
  const payload = (source: CapturedRangeCopySource) => ({...source, sheet: {...source.sheet, cells: entries(source.sheet.cells)},
    ...(source.values === undefined ? {} : {values: entries(source.values)})});
  return equalData(payload(captured), payload(current));
}
