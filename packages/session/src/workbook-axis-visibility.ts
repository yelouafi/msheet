import {normalizeBounds} from "@msheet/core/bounds";
import {expandBoundsToMergedRegions, resolveMergeAnchor} from "@msheet/core/merges";
import {ownData, type Immutable} from "@msheet/core/owned-data";
import type {SelectionState} from "@msheet/core/types";
import type {WorkbookSnapshot, WorkbookSheetDetails} from "@msheet/workbook-runtime";
import type {WorkbookSessionSnapshot} from "./workbook-session";

export type WorkbookAxisVisibilityCommand = {
  readonly kind: "session.setSelectedAxisVisibility";
  readonly axis: "row" | "column";
  readonly operation: "hide" | "show";
};
type Interval = {start: number; end: number};
type Axis = WorkbookAxisVisibilityCommand["axis"];
type AxisVisibility = {manual: Interval[]; effective: Interval[]};
const visibilityCache = new WeakMap<WorkbookSheetDetails, Partial<Record<Axis, AxisVisibility>>>();

function mergeIntervals(intervals: Interval[]): Interval[] {
  intervals.sort((a, b) => a.start - b.start || a.end - b.end);
  const result: Interval[] = [];
  for (const interval of intervals) {
    const previous = result.at(-1);
    if (previous && interval.start <= previous.end + 1) previous.end = Math.max(previous.end, interval.end);
    else result.push({...interval});
  }
  return result;
}
function mapIntervals(map: Readonly<Record<number, boolean>>): Interval[] {
  return Object.keys(map).filter(key => map[Number(key)]).map(key => ({start: Number(key), end: Number(key)}));
}
function visibility(sheet: WorkbookSheetDetails, axis: Axis) {
  const cached = visibilityCache.get(sheet)?.[axis];
  if (cached) return cached;
  const manual = mergeIntervals(mapIntervals(axis === "row" ? sheet.hiddenRows : sheet.hiddenColumns));
  const groups = axis === "row" ? sheet.rowGroups : sheet.columnGroups;
  const effective = mergeIntervals([...manual, ...(axis === "row" ? mapIntervals(sheet.filteredRows) : []),
    ...groups.filter(group => group.collapsed).map(group => ({start: group.start, end: group.end}))]);
  const result = {manual, effective};
  visibilityCache.set(sheet, {...visibilityCache.get(sheet), [axis]: result});
  return result;
}
/** Whether a row or column is out of view: hidden, filtered out (rows) or inside a collapsed group. */
export function isWorkbookAxisIndexHidden(sheet: WorkbookSheetDetails, axis: Axis, index: number) {
  return visibility(sheet, axis).effective.some(interval => index >= interval.start && index <= interval.end);
}
export function getSelectedWorkbookAxisBand(sheet: WorkbookSheetDetails, selection: Immutable<SelectionState>, axis: Axis) {
  const bounds = normalizeBounds(selection.ranges.length === 1 ? selection.ranges[0] : {start: selection.activeCell, end: selection.activeCell});
  const whole = selection.ranges.length === 1 && (axis === "row" ? bounds.topLeft.col === 0 && bounds.bottomRight.col === sheet.columns - 1
    : bounds.topLeft.row === 0 && bounds.bottomRight.row === sheet.rows - 1);
  const key = axis === "row" ? "row" : "col";
  return {whole, start: whole ? bounds.topLeft[key] : selection.activeCell[key], end: whole ? bounds.bottomRight[key] : selection.activeCell[key]};
}
/** Skip whole hidden runs, including collapsed groups, without walking the grid. */
function nearestVisible(start: number, size: number, hidden: readonly Interval[]): number | null {
  let forward = start;
  for (const interval of hidden) {
    if (interval.end < forward) continue;
    if (interval.start > forward) break;
    forward = interval.end + 1;
  }
  if (forward < size) return forward;
  let backward = start - 1;
  for (let index = hidden.length - 1; index >= 0; index--) {
    const interval = hidden[index];
    if (interval.start > backward) continue;
    if (interval.end < backward) break;
    backward = interval.start - 1;
  }
  return backward >= 0 ? backward : null;
}
function plan(sheet: WorkbookSheetDetails, selection: Immutable<SelectionState>, axis: Axis) {
  const selected = getSelectedWorkbookAxisBand(sheet, selection, axis), hidden = visibility(sheet, axis), size = axis === "row" ? sheet.rows : sheet.columns;
  const first = nearestVisible(selected.start, size, hidden.effective);
  const hideChanges = first !== null && first >= selected.start && first <= selected.end;
  const after = nearestVisible(selected.start, size, mergeIntervals([...hidden.effective, selected]));
  const showRanges = hidden.manual.filter(interval => interval.end >= selected.start - 1 && interval.start <= selected.end + 1);
  return {selected, hideChanges, after, showRanges};
}

export function getWorkbookAxisVisibilityOptions(snapshot: WorkbookSessionSnapshot, axis: Axis) {
  const sheet = snapshot.workbook.sheet(snapshot.activeSheetId), result = plan(sheet, snapshot.selection, axis);
  const enabled = !snapshot.editing && (!sheet.protection || sheet.protection.permissions[axis === "row" ? "formatRows" : "formatColumns"]);
  return ownData((["hide", "show"] as const).map(operation => ({operation,
    enabled: enabled && (operation === "hide" ? result.hideChanges && result.after !== null : result.showRanges.length > 0),
    command: {kind: "session.setSelectedAxisVisibility" as const, axis, operation}})));
}

export function prepareWorkbookAxisVisibility(workbook: WorkbookSnapshot, sheetId: string,
  selection: Immutable<SelectionState>, command: WorkbookAxisVisibilityCommand) {
  const reject = (message: string) => ({status: "rejected" as const, code: "invalidAxisVisibilitySelection", message});
  if (!["row", "column"].includes(command.axis) || !["hide", "show"].includes(command.operation)) return reject("Unknown axis visibility operation.");
  const info = workbook.sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  if (!info || selection.ranges.some(range => [range.start, range.end].some(cell => cell.row >= info.rows || cell.col >= info.columns)))
    return reject("The selected cells are no longer available.");
  const result = plan(workbook.sheet(sheetId), selection, command.axis);
  if (command.operation === "hide" && result.after === null) return reject("At least one row or column must remain visible.");
  const ranges = command.operation === "show" ? result.showRanges : result.hideChanges ? [{start: result.selected.start, end: result.selected.end}] : [];
  return {status: "prepared" as const, command: {kind: "sheet.setAxisRangeVisibility" as const, sheetId, axis: command.axis,
    ranges, hidden: command.operation === "hide"}};
}

/** Derive completion from the committed visibility, including any recalculated
 * filters. Showing manual overrides never clears filtering or collapsed groups. */
export function completeWorkbookAxisVisibility(workbook: WorkbookSnapshot, sheetId: string,
  selection: Immutable<SelectionState>, command: WorkbookAxisVisibilityCommand) {
  if (command.operation !== "hide") return null;
  const sheet = workbook.sheet(sheetId), selected = getSelectedWorkbookAxisBand(sheet, selection, command.axis);
  const next = nearestVisible(selected.start, command.axis === "row" ? sheet.rows : sheet.columns, visibility(sheet, command.axis).effective);
  if (next === null) return null;
  const cell = {...selection.activeCell, [command.axis === "row" ? "row" : "col"]: next};
  const start = selected.whole ? command.axis === "row" ? {row: next, col: 0} : {row: 0, col: next} : cell;
  const end = selected.whole ? command.axis === "row" ? {row: next, col: sheet.columns - 1} : {row: sheet.rows - 1, col: next} : cell;
  const bounds = expandBoundsToMergedRegions(sheet, {topLeft: start, bottomRight: end});
  return {activeSheetId: sheetId, selection: {activeCell: resolveMergeAnchor(sheet, start), ranges: [{start: bounds.topLeft, end: bounds.bottomRight}]},
    focus: {...start, axis: command.axis}};
}

/** Evaluate hypothetical outline visibility using sparse metadata only. */
export function hasVisibleWorkbookAxisWithGroups(sheet: WorkbookSheetDetails, axis: Axis,
  groups: WorkbookSheetDetails["rowGroups"]) {
  const candidate = {...sheet, [axis === "row" ? "rowGroups" : "columnGroups"]: groups};
  return nearestVisible(0, axis === "row" ? sheet.rows : sheet.columns, visibility(candidate, axis).effective) !== null;
}

export function reconcileWorkbookOutlineSelection(workbook: WorkbookSnapshot, sheetId: string,
  selection: Immutable<SelectionState>, axis: Axis) {
  const sheet = workbook.sheet(sheetId), index = selection.activeCell[axis === "row" ? "row" : "col"];
  const next = nearestVisible(index, axis === "row" ? sheet.rows : sheet.columns, visibility(sheet, axis).effective);
  if (next === index || next === null) return null;
  // Preserve whole-axis selection semantics, starting from the active hidden entry.
  const selected = getSelectedWorkbookAxisBand(sheet, selection, axis);
  const cell = {...selection.activeCell, [axis === "row" ? "row" : "col"]: next};
  const start = selected.whole ? axis === "row" ? {row: next, col: 0} : {row: 0, col: next} : cell;
  const end = selected.whole ? axis === "row" ? {row: next, col: sheet.columns - 1} : {row: sheet.rows - 1, col: next} : cell;
  const bounds = expandBoundsToMergedRegions(sheet, {topLeft: start, bottomRight: end});
  return {activeSheetId: sheetId, selection: {activeCell: resolveMergeAnchor(sheet, start), ranges: [{start: bounds.topLeft, end: bounds.bottomRight}]},
    focus: {...start, axis}};
}

export function getWorkbookVisibleAxisEdges(sheet: WorkbookSheetDetails, axis: Axis) {
  const size = axis === "row" ? sheet.rows : sheet.columns, hidden = visibility(sheet, axis).effective;
  return {first: nearestVisible(0, size, hidden), last: nearestVisible(size - 1, size, hidden)};
}
