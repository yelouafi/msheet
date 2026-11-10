import {WHOLE_AXIS_END} from "@msheet/core/cell-address";
import {axisSpans} from "@msheet/workbook-runtime";
import {normalizeBounds} from "@msheet/core/bounds";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SelectionState} from "@msheet/core/types";

/** A captured range target as a tracker sees it: still resolved, or lost (deleted, or its position unknowable). */
export type WorkbookRangeTargetState =
  | {readonly status: "resolved"; readonly sheetId: string; readonly selection: Immutable<SelectionState>}
  | {readonly status: "lost"; readonly sheetId: string};
type Change = {readonly sheetId: string; readonly axis: "row" | "column"; readonly operation: "insert" | "delete"; readonly index: number;
  readonly count: number;
  /** A cell shift's lane, in cross-axis coordinates (columns for a row shift, rows for a column shift). */
  readonly lane?: {readonly start: number; readonly end: number}};
type Sheet = {readonly id: string; readonly rows: number; readonly columns: number};
type Box = {top: number; left: number; bottom: number; right: number; whole?: SelectionState["ranges"][number]["whole"]};

/** The changes that undo `changes`: the inverse of each, in reverse order. */
export function invertWorkbookStructuralChanges<T extends Change>(changes: readonly T[]): T[] {
  return [...changes].reverse().map(change => ({...change, operation: change.operation === "insert" ? "delete" : "insert"}));
}

/**
 * Moves a captured target through committed splices and cell shifts, unlike the selection memory: a range wholly inside
 * a deleted span is dropped (the target is lost once none is left), a partly deleted range shrinks to what remains, and
 * a cell shift whose lane only partly covers a range makes the target lost (its cells no longer form that range).
 * Whole intent is expanded to worksheet space before testing a shift's lane. A whole interval stays whole through
 * a splice on that axis, matching rule coverage; its orthogonal interval still moves or disappears. Only after the
 * transform are ranges fitted to the finite grid for selection publication; a missing worksheet loses the target.
 */
export function rebaseWorkbookRangeTarget(state: WorkbookRangeTargetState, changes: readonly Change[],
  sheets: readonly Sheet[]): WorkbookRangeTargetState {
  if (state.status === "lost") return state;
  const lost = ownData({status: "lost" as const, sheetId: state.sheetId});
  let boxes: Box[] = state.selection.ranges.map(range => {
    const {topLeft, bottomRight} = normalizeBounds(range), spans = axisSpans(range.whole);
    return {top: spans.rows ? 0 : topLeft.row, left: spans.cols ? 0 : topLeft.col,
      bottom: spans.rows ? WHOLE_AXIS_END.row : bottomRight.row, right: spans.cols ? WHOLE_AXIS_END.col : bottomRight.col,
      ...(range.whole ? {whole: range.whole} : {})};
  });
  let active: {row: number; col: number} | null = {...state.selection.activeCell};
  for (const change of changes) {
    if (change.sheetId !== state.sheetId) continue;
    const rows = change.axis === "row", first = change.index, last = change.index + change.count - 1;
    const outside = (low: number, high: number) => !!change.lane && (high < change.lane.start || low > change.lane.end);
    const next: Box[] = [];
    for (const box of boxes) {
      const low = rows ? box.top : box.left, high = rows ? box.bottom : box.right;
      const crossLow = rows ? box.left : box.top, crossHigh = rows ? box.right : box.bottom;
      if (outside(crossLow, crossHigh)) {next.push(box); continue;}
      // A shift across part of the range splits it, unless the range lies wholly before the shifted cells.
      if (change.lane && (crossLow < change.lane.start || crossHigh > change.lane.end)) {
        if (high < first) {next.push(box); continue;}
        return lost;
      }
      const spans = axisSpans(box.whole);
      if (rows ? spans.rows : spans.cols) {next.push(box); continue;}
      let start: number, end: number;
      if (change.operation === "insert") {
        start = low < first ? low : low + change.count; end = high < first ? high : high + change.count;
      } else {
        if (low >= first && high <= last) continue;
        start = low < first ? low : low <= last ? first : low - change.count;
        end = high < first ? high : high <= last ? first - 1 : high - change.count;
      }
      next.push(rows ? {...box, top: start, bottom: end} : {...box, left: start, right: end});
    }
    if (!next.length) return lost;
    boxes = next;
    if (active) {
      const value: number = rows ? active.row : active.col, cross: number = rows ? active.col : active.row;
      if (!outside(cross, cross)) {
        const moved: number | null = change.operation === "insert" ? (value < first ? value : value + change.count)
          : value < first ? value : value <= last ? null : value - change.count;
        active = moved === null ? null : rows ? {...active, row: moved} : {...active, col: moved};
      }
    }
  }
  const sheet = sheets.find(candidate => candidate.id === state.sheetId);
  if (!sheet) return lost;
  boxes = boxes.filter(box => box.top < sheet.rows && box.left < sheet.columns)
    .map(box => ({...box, bottom: Math.min(box.bottom, sheet.rows - 1), right: Math.min(box.right, sheet.columns - 1)}));
  if (!boxes.length) return lost;
  const inside = (cell: {row: number; col: number}) => boxes.some(box => cell.row >= box.top && cell.row <= box.bottom && cell.col >= box.left && cell.col <= box.right);
  const activeCell = active && inside(active) ? active : {row: boxes[0].top, col: boxes[0].left};
  return ownData({status: "resolved" as const, sheetId: state.sheetId, selection: {activeCell,
    ranges: boxes.map(box => ({start: {row: box.top, col: box.left}, end: {row: box.bottom, col: box.right},
      ...(box.whole ? {whole: box.whole} : {})}))}});
}

/**
 * A restore (undo or redo) of a history entry for a target its checkpoint does not know: moved by the entry's recorded
 * coordinate changes, inverted for undo. With none on record its position cannot be known, so it is lost (fail loud).
 */
export function restoreWorkbookRangeTarget(state: WorkbookRangeTargetState, recorded: readonly Change[] | undefined,
  direction: "undo" | "redo", sheets: readonly Sheet[]): WorkbookRangeTargetState {
  if (!recorded) return ownData({status: "lost" as const, sheetId: state.sheetId});
  return rebaseWorkbookRangeTarget(state, direction === "undo" ? invertWorkbookStructuralChanges(recorded) : recorded, sheets);
}
