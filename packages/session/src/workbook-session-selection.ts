import { ownData, type Immutable } from "@msheet/core/owned-data";
import {isCoordInBounds, normalizeBounds} from "@msheet/core/bounds";
import {axisSpans} from "@msheet/workbook-runtime";
import { createSelection } from "@msheet/core/selection";
import {MAX_ROWS, MAX_COLS} from "@msheet/core/cell-address";
import type { SelectionState } from "@msheet/core/types";

export interface SessionSelectionSheet {readonly id: string; readonly rows: number; readonly columns: number; readonly visibility: "visible" | "hidden"}
export interface WorkbookSessionSelection {readonly activeSheetId: string; readonly selection: Immutable<SelectionState>}
function validWhole(value: unknown): value is NonNullable<SelectionState["ranges"][number]["whole"]> {
  return value === "rows" || value === "columns" || value === "sheet";
}

/** The sole owner of finite selection coordinates for whole-axis intent. */
export function pinWholeSelection(sheet: {readonly rows: number; readonly columns: number}, selection: Immutable<SelectionState>): SelectionState {
  const clamp = (coord: {readonly row: number; readonly col: number}) => ({
    row: Math.max(0, Math.min(coord.row, sheet.rows - 1)), col: Math.max(0, Math.min(coord.col, sheet.columns - 1))});
  return {...selection, activeCell: clamp(selection.activeCell), ranges: selection.ranges.map(range => {
    const start = clamp(range.start), end = clamp(range.end);
    const spans = axisSpans(range.whole);
    if (spans.rows) {start.row = 0; end.row = sheet.rows - 1;}
    if (spans.cols) {start.col = 0; end.col = sheet.columns - 1;}
    return {...range, start, end};
  })};
}

export function selectWorkbookSessionRange(sheets: readonly SessionSelectionSheet[], sheetId: string, input: Immutable<SelectionState>): WorkbookSessionSelection {
  const selection = ownData(input), sheet = sheets.find(sheet => sheet.id === sheetId && sheet.visibility === "visible");
  if (!sheet) throw new RangeError("Selection requires a visible worksheet.");
  if (!selection.ranges.length) throw new RangeError("Selection requires at least one range.");
  for (const coord of [selection.activeCell, ...selection.ranges.flatMap(range => [range.start, range.end])]) {
    if (!Number.isSafeInteger(coord.row) || !Number.isSafeInteger(coord.col) || coord.row < 0 || coord.col < 0
      || coord.row >= sheet.rows || coord.col >= sheet.columns) throw new RangeError("Selection is outside its worksheet.");
  }
  for (const range of selection.ranges) {
    if (range.whole !== undefined && !validWhole(range.whole)) throw new RangeError("Unknown whole-axis selection.");
  }
  const active = selection.activeCell;
  const ranges = selection.ranges.map(range => {
    const {topLeft, bottomRight} = normalizeBounds(range), spans = axisSpans(range.whole);
    const columns = spans.rows || sheet.rows === MAX_ROWS && topLeft.row === 0 && bottomRight.row === MAX_ROWS - 1;
    const rows = spans.cols || sheet.columns === MAX_COLS && topLeft.col === 0 && bottomRight.col === MAX_COLS - 1;
    const whole: SelectionState["ranges"][number]["whole"] = rows && columns ? "sheet" : rows ? "rows" : columns ? "columns" : undefined;
    return whole ? {...range, whole} : range;
  });
  const pinned = pinWholeSelection(sheet, {...selection, ranges});
  if (!pinned.ranges.some(range => isCoordInBounds(normalizeBounds(range), active))) throw new RangeError("Active cell must belong to the selection.");
  return ownData({activeSheetId: sheetId, selection: pinned});
}
export function reconcileWorkbookSessionSelection(sheets: readonly SessionSelectionSheet[], previous?: WorkbookSessionSelection): WorkbookSessionSelection {
  const previousIndex = sheets.findIndex(sheet => sheet.id === previous?.activeSheetId);
  let sheet = previousIndex >= 0 && sheets[previousIndex].visibility === "visible" ? sheets[previousIndex] : undefined;
  if (!sheet && previousIndex >= 0) {
    // Hidden tabs retain their position: prefer the next visible neighbor, then
    // the preceding one. Deleted tabs have no position and use the first visible.
    for (let index = previousIndex + 1; index < sheets.length && !sheet; index++)
      if (sheets[index].visibility === "visible") sheet = sheets[index];
    for (let index = previousIndex - 1; index >= 0 && !sheet; index--)
      if (sheets[index].visibility === "visible") sheet = sheets[index];
  }
  sheet ??= sheets.find(sheet => sheet.visibility === "visible");
  if (!sheet) throw new Error("Workbook has no visible worksheet.");
  if (!previous || sheet.id !== previous.activeSheetId) return ownData({activeSheetId: sheet.id, selection: createSelection({row: 0, col: 0})});
  return ownData({activeSheetId: sheet.id, selection: pinWholeSelection(sheet, previous.selection)});
}

export function sameWorkbookSessionSelection(a: WorkbookSessionSelection, b: WorkbookSessionSelection): boolean {
  const same = (x: {readonly row: number; readonly col: number}, y: {readonly row: number; readonly col: number}) => x.row === y.row && x.col === y.col;
  return a.activeSheetId === b.activeSheetId && same(a.selection.activeCell, b.selection.activeCell)
    && a.selection.ranges.length === b.selection.ranges.length
    && a.selection.ranges.every((range, index) => range.whole === b.selection.ranges[index].whole && same(range.start, b.selection.ranges[index].start) && same(range.end, b.selection.ranges[index].end));
}

export type WorkbookSelectionMemory = Immutable<Record<string, SelectionState>>;
export interface WorkbookSessionNavigation {readonly activeSheetId: string; readonly selections: WorkbookSelectionMemory}

/** Browser preferences are untrusted and never determine whether content opens.
 * Validate once at initialization; ordinary navigation continues through select. */
export function initializeWorkbookNavigation(sheets: readonly SessionSelectionSheet[], input: unknown) {
  const record = input && typeof input === "object" ? input as Partial<WorkbookSessionNavigation> : {};
  const saved = record.selections && typeof record.selections === "object" ? record.selections : {};
  const memory: Record<string, SelectionState> = Object.create(null);
  for (const sheet of sheets) {
    const value = saved[sheet.id];
    if (!value || typeof value !== "object") continue;
    const point = (input: unknown) => {
      const value = input as {row?: unknown; col?: unknown} | null;
      return value && Number.isSafeInteger(value.row) && Number.isSafeInteger(value.col)
        && (value.row as number) >= 0 && (value.col as number) >= 0
        ? {row: value.row as number, col: value.col as number} : null;
    };
    const active = point(value.activeCell);
    if (!active) continue;
    const ranges = Array.isArray(value.ranges) ? value.ranges.flatMap(range => {
      if (!range || typeof range !== "object") return [];
      const start = point(range.start), end = point(range.end);
      return start && end ? [{start, end, whole: validWhole(range.whole) ? range.whole : undefined}] : [];
    }) : [];
    const pinned = pinWholeSelection(sheet, {activeCell: active, ranges});
    const member = pinned.ranges.some(range => isCoordInBounds(normalizeBounds(range), pinned.activeCell));
    memory[sheet.id] = member ? pinned : createSelection(pinned.activeCell);
  }
  const preferred = typeof record.activeSheetId === "string" ? record.activeSheetId : "";
  let selection = reconcileWorkbookSessionSelection(sheets, {activeSheetId: preferred, selection: memory[preferred] ?? createSelection({row: 0, col: 0})});
  if (memory[selection.activeSheetId]) selection = reconcileWorkbookSessionSelection(sheets, {activeSheetId: selection.activeSheetId, selection: memory[selection.activeSheetId]});
  return {selection, memory: ownData({...memory, [selection.activeSheetId]: selection.selection})};
}
export function reconcileWorkbookSelectionMemory(sheets: readonly SessionSelectionSheet[], memory: WorkbookSelectionMemory): WorkbookSelectionMemory {
  const result: Record<string, Immutable<SelectionState>> = Object.create(null);
  for (const sheet of sheets) {
    const selection = memory[sheet.id];
    if (!selection) continue;
    result[sheet.id] = pinWholeSelection(sheet, selection);
  }
  return ownData(result);
}

/** Apply committed splices in command order, clamping after each operation so
 * a deleted tail selection cannot drift into a later insertion in the batch. */
export function rebaseWorkbookSelectionMemory(sheets: readonly SessionSelectionSheet[], memory: WorkbookSelectionMemory,
  changes: readonly {readonly sheetId: string; readonly axis: "row" | "column"; readonly operation: "insert" | "delete"; readonly index: number; readonly count: number;
    readonly lane?: {readonly start: number; readonly end: number}}[]): WorkbookSelectionMemory {
  const result = {...memory}, dimensions = new Map(sheets.map(sheet => [sheet.id, {rows: sheet.rows, columns: sheet.columns}]));
  for (const change of changes) {
    const selection = result[change.sheetId], size = dimensions.get(change.sheetId);
    if (!selection || !size) continue;
    const key = change.axis === "row" ? "row" : "col", dimension = change.axis === "row" ? "rows" : "columns";
    const other = key === "row" ? "col" : "row";
    if (!change.lane) size[dimension] += change.operation === "insert" ? change.count : -change.count;
    const transform = (coord: {readonly row: number; readonly col: number}) => {
      if (change.lane && (coord[other] < change.lane.start || coord[other] > change.lane.end)) return coord;
      const value = coord[key];
      const next = value < change.index ? value : change.operation === "insert" ? value + change.count
        : value < change.index + change.count ? change.index : value - change.count;
      return {...coord, [key]: Math.min(next, size[dimension] - 1)};
    };
    result[change.sheetId] = pinWholeSelection(size, {activeCell: transform(selection.activeCell), ranges: selection.ranges.map(range => {
      if (!change.lane) return {...range, start: transform(range.start), end: transform(range.end)};
      const first = Math.min(range.start[other], range.end[other]), last = Math.max(range.start[other], range.end[other]);
      if (last < change.lane.start || first > change.lane.end) return range;
      const start = transform({...range.start, [other]: Math.max(first, change.lane.start)})[key];
      const end = transform({...range.end, [other]: Math.max(first, change.lane.start)})[key];
      const partial = first < change.lane.start || last > change.lane.end;
      const low = partial ? Math.min(start, end, range.start[key], range.end[key]) : Math.min(start, end);
      const high = partial ? Math.max(start, end, range.start[key], range.end[key]) : Math.max(start, end);
      return {...range, start: {...range.start, [key]: range.start[key] <= range.end[key] ? low : high},
        end: {...range.end, [key]: range.start[key] <= range.end[key] ? high : low}};
    })});
  }
  return ownData(result);
}
