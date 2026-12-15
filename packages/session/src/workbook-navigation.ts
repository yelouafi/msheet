import { normalizeBounds } from "@msheet/core/bounds";
import { expandBoundsToMergedRegions, getMergeBounds, resolveMergeAnchor } from "@msheet/core/merges";
import type { Immutable } from "@msheet/core/owned-data";
import type { CellCoord, CellRange, SelectionRange, SelectionState } from "@msheet/core/types";
import type { WorkbookSheetDetails } from "@msheet/workbook-runtime";

export type WorkbookNavigationDirection = "up" | "down" | "left" | "right";

/** One construction for whole intent, including merges and per-axis orientation. */
export function resolveWholeArea(sheet: WorkbookSheetDetails, range: Immutable<CellRange>, whole: NonNullable<SelectionRange["whole"]>): SelectionRange {
  const pinned = {
    start: {row: whole === "columns" || whole === "sheet" ? 0 : range.start.row,
      col: whole === "rows" || whole === "sheet" ? 0 : range.start.col},
    end: {row: whole === "columns" || whole === "sheet" ? sheet.rows - 1 : range.end.row,
      col: whole === "rows" || whole === "sheet" ? sheet.columns - 1 : range.end.col},
  };
  const expanded = expandBoundsToMergedRegions(sheet, normalizeBounds(pinned));
  return {whole,
    start: {row: range.start.row <= range.end.row ? expanded.topLeft.row : expanded.bottomRight.row,
      col: range.start.col <= range.end.col ? expanded.topLeft.col : expanded.bottomRight.col},
    end: {row: range.start.row <= range.end.row ? expanded.bottomRight.row : expanded.topLeft.row,
      col: range.start.col <= range.end.col ? expanded.bottomRight.col : expanded.topLeft.col},
  };
}

/** Step past hidden, collapsed and (for rows) filtered indices; never grow the grid. */
export function nextNavigableIndex(sheet: WorkbookSheetDetails, axis: "row" | "col", from: number, forward: boolean): number | null {
  const vertical = axis === "row";
  const limit = vertical ? sheet.rows : sheet.columns;
  const hidden = vertical ? sheet.hiddenRows : sheet.hiddenColumns;
  const groups = vertical ? sheet.rowGroups : sheet.columnGroups;
  let index = from + (forward ? 1 : -1);
  while (index >= 0 && index < limit) {
    const group = groups.find(group => group.collapsed && index >= group.start && index <= group.end);
    if (group) {index = forward ? group.end + 1 : group.start - 1; continue;}
    if (!hidden[index] && !(vertical && sheet.filteredRows[index])) return index;
    index += forward ? 1 : -1;
  }
  return null;
}

/** Keep the unexpanded focus separately so Shift can shrink across merged cells. */
export function navigateWorkbookSelection(sheet: WorkbookSheetDetails, selection: Immutable<SelectionState>,
  direction: WorkbookNavigationDirection, extend: false, previousFocus?: CellCoord): {selection: SelectionState; focus: CellCoord};
export function navigateWorkbookSelection(sheet: WorkbookSheetDetails, selection: Immutable<SelectionState>,
  direction: WorkbookNavigationDirection, extend: boolean, previousFocus?: CellCoord): {selection: SelectionState; focus: CellCoord & {axis?: "row" | "column"}} | null;
export function navigateWorkbookSelection(
  sheet: WorkbookSheetDetails,
  selection: Immutable<SelectionState>,
  direction: WorkbookNavigationDirection,
  extend: boolean,
  previousFocus?: CellCoord,
): { selection: SelectionState; focus: CellCoord & {axis?: "row" | "column"} } | null {
  const last = selection.ranges[selection.ranges.length - 1];
  const vertical = direction === "up" || direction === "down";
  const forward = direction === "down" || direction === "right";
  const axis = vertical ? "row" : "col";
  if (extend && last.whole) {
    if (last.whole === "sheet" || vertical !== (last.whole === "rows")) return null;
    const index = nextNavigableIndex(sheet, axis, (previousFocus ?? last.end)[axis], forward);
    if (index === null) return null;
    const anchor = resolveMergeAnchor(sheet, selection.activeCell);
    const range = last.whole === "columns"
      ? {start: {row: 0, col: anchor.col}, end: {row: sheet.rows - 1, col: index}}
      : {start: {row: anchor.row, col: 0}, end: {row: index, col: sheet.columns - 1}};
    return {selection: {activeCell: {...selection.activeCell}, ranges: [
      ...selection.ranges.slice(0, -1).map(range => ({...range, start: {...range.start}, end: {...range.end}})),
      resolveWholeArea(sheet, range, last.whole),
    ]}, focus: {...selection.activeCell, [axis]: index, axis: vertical ? "row" : "column"}};
  }
  const origin = extend ? previousFocus ?? last.end : selection.activeCell;
  const bounds = getMergeBounds(sheet, origin);
  const index = nextNavigableIndex(sheet, axis, (forward ? bounds.bottomRight : bounds.topLeft)[axis], forward);
  const focus = index === null ? {...origin} : resolveMergeAnchor(sheet, {...bounds.topLeft, [axis]: index});
  const anchor = resolveMergeAnchor(sheet, extend ? selection.activeCell : focus);
  const expanded = expandBoundsToMergedRegions(sheet, normalizeBounds({ start: anchor, end: focus }));
  const range = {
    start: { row: focus.row >= anchor.row ? expanded.topLeft.row : expanded.bottomRight.row,
      col: focus.col >= anchor.col ? expanded.topLeft.col : expanded.bottomRight.col },
    end: { row: focus.row >= anchor.row ? expanded.bottomRight.row : expanded.topLeft.row,
      col: focus.col >= anchor.col ? expanded.bottomRight.col : expanded.topLeft.col },
  };
  return { focus, selection: { activeCell: anchor,
    ranges: extend ? [...selection.ranges.slice(0, -1).map(range => ({ ...range, start: { ...range.start }, end: { ...range.end } })), range] : [range] } };
}

/** Resolve pointer selection in spreadsheet terms, including merged regions. */
export function selectWorkbookCell(sheet: WorkbookSheetDetails, cell: CellCoord,
  previous: Immutable<SelectionState> | null): SelectionState {
  if (!Number.isSafeInteger(cell.row) || !Number.isSafeInteger(cell.col) || cell.row < 0 || cell.col < 0
    || cell.row >= sheet.rows || cell.col >= sheet.columns) throw new RangeError("Selection is outside its worksheet.");
  const focus = resolveMergeAnchor(sheet, cell);
  const anchor = resolveMergeAnchor(sheet, previous?.activeCell ?? focus);
  const expanded = expandBoundsToMergedRegions(sheet, normalizeBounds({start: anchor, end: focus}));
  return {activeCell: anchor, ranges: [...(previous?.ranges.slice(0, -1).map(range => ({...range})) ?? []), {
    start: {row: focus.row >= anchor.row ? expanded.topLeft.row : expanded.bottomRight.row,
      col: focus.col >= anchor.col ? expanded.topLeft.col : expanded.bottomRight.col},
    end: {row: focus.row >= anchor.row ? expanded.bottomRight.row : expanded.topLeft.row,
      col: focus.col >= anchor.col ? expanded.bottomRight.col : expanded.topLeft.col},
  }]};
}

/** Header ranges cover hidden cells, but their active cell should remain visible. */
export function resolveWorkbookHeaderActiveCell(sheet: WorkbookSheetDetails, cell: CellCoord, header: "row" | "column" | "all"): CellCoord {
  const visibleIndex = (index: number, vertical: boolean): number => {
    const limit = vertical ? sheet.rows : sheet.columns;
    const hidden = vertical ? sheet.hiddenRows : sheet.hiddenColumns;
    const groups = vertical ? sheet.rowGroups : sheet.columnGroups;
    for (const step of [1, -1]) {
      let candidate = index;
      while (candidate >= 0 && candidate < limit) {
        const group = groups.find(group => group.collapsed && candidate >= group.start && candidate <= group.end);
        if (group) {candidate = step === 1 ? group.end + 1 : group.start - 1; continue;}
        if (!hidden[candidate] && !(vertical && sheet.filteredRows[candidate])) return candidate;
        candidate += step;
      }
    }
    return index;
  };
  return resolveMergeAnchor(sheet, {row: header === "row" ? cell.row : visibleIndex(cell.row, true),
    col: header === "column" ? cell.col : visibleIndex(cell.col, false)});
}
