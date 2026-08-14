import { normalizeBounds, type RectBounds } from "@msheet/core/bounds";
import type { CellCoord, SelectionState } from "@msheet/core/types";
import type { SpreadsheetEngine } from "@msheet/workbook";

type Axis = "row" | "column";
type HiddenAxisMode = "effective" | "manual";

export interface HiddenAxisSegment {
  start: number;
  count: number;
}

export interface StructuralActionContext {
  engine: SpreadsheetEngine;
  activeSheetId: string;
  selection: SelectionState;
  blocked: boolean;
  withDocumentHistory: (action: () => void) => void;
  withDocumentHistoryResult: <T>(
    action: () => T,
    shouldRecord?: (result: T) => boolean,
  ) => T;
  setSelectionFocus: (coord: CellCoord) => CellCoord;
  setSelection: (selection: SelectionState) => void;
  buildSelectionState: (anchor: CellCoord, extent: CellCoord) => SelectionState;
}

function getWholeRowSelectionBounds(context: StructuralActionContext): RectBounds | null {
  if (context.selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(context.selection.ranges[0]);
  const { cols } = context.engine.getState().config;
  return bounds.topLeft.col === 0 && bounds.bottomRight.col === cols - 1
    ? bounds
    : null;
}

function getWholeColumnSelectionBounds(context: StructuralActionContext): RectBounds | null {
  if (context.selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(context.selection.ranges[0]);
  const { rows } = context.engine.getState().config;
  return bounds.topLeft.row === 0 && bounds.bottomRight.row === rows - 1
    ? bounds
    : null;
}

function getSingleSelectionBounds(context: StructuralActionContext): RectBounds | null {
  if (context.selection.ranges.length !== 1) return null;
  return normalizeBounds(context.selection.ranges[0]);
}

function getHiddenAxisMap(
  context: StructuralActionContext,
  axis: Axis,
  mode: HiddenAxisMode = "effective",
): Record<number, boolean> {
  const sheet = context.engine.getSheet(context.activeSheetId);
  if (mode === "effective") {
    return axis === "row"
      ? context.engine.getEffectiveHiddenRows(context.activeSheetId)
      : context.engine.getEffectiveHiddenColumns(context.activeSheetId);
  }

  return axis === "row"
    ? (sheet?.hiddenRows ?? {})
    : (sheet?.hiddenColumns ?? {});
}

function findNearestVisibleAxisIndex(
  context: StructuralActionContext,
  axis: Axis,
  index: number,
): number {
  const { rows, cols } = context.engine.getState().config;
  const limit = axis === "row" ? rows : cols;
  const hiddenMap = getHiddenAxisMap(context, axis);
  const clamped = Math.max(0, Math.min(index, limit - 1));

  if (!hiddenMap[clamped]) {
    return clamped;
  }

  for (let forward = clamped + 1; forward < limit; forward += 1) {
    if (!hiddenMap[forward]) {
      return forward;
    }
  }

  for (let backward = clamped - 1; backward >= 0; backward -= 1) {
    if (!hiddenMap[backward]) {
      return backward;
    }
  }

  return clamped;
}

function getAdjacentHiddenSegments(
  context: StructuralActionContext,
  axis: Axis,
  start: number,
  end: number,
  mode: HiddenAxisMode = "effective",
): HiddenAxisSegment[] {
  const { rows, cols } = context.engine.getState().config;
  const limit = axis === "row" ? rows : cols;
  const hiddenMap = getHiddenAxisMap(context, axis, mode);
  const segments: HiddenAxisSegment[] = [];

  let beforeStart = start - 1;
  if (beforeStart >= 0 && hiddenMap[beforeStart]) {
    while (beforeStart >= 0 && hiddenMap[beforeStart]) {
      beforeStart -= 1;
    }
    segments.push({
      start: beforeStart + 1,
      count: start - beforeStart - 1,
    });
  }

  let afterEnd = end + 1;
  if (afterEnd < limit && hiddenMap[afterEnd]) {
    while (afterEnd < limit && hiddenMap[afterEnd]) {
      afterEnd += 1;
    }
    segments.push({
      start: end + 1,
      count: afterEnd - end - 1,
    });
  }

  return segments;
}

export function hideRows(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { cols } = context.engine.getState().config;
  const rowBounds = getWholeRowSelectionBounds(context);
  const startRow = rowBounds?.topLeft.row ?? context.selection.activeCell.row;
  const rowCount = rowBounds ? rowBounds.bottomRight.row - rowBounds.topLeft.row + 1 : 1;
  let hidden = false;
  context.withDocumentHistory(() => {
    hidden = context.engine.hideRows(context.activeSheetId, startRow, rowCount);
  });
  if (!hidden) return false;

  const nextRow = findNearestVisibleAxisIndex(context, "row", startRow);
  if (rowBounds) {
    context.setSelectionFocus({ row: nextRow, col: 0 });
    context.setSelection(context.buildSelectionState(
      { row: nextRow, col: 0 },
      { row: nextRow, col: cols - 1 },
    ));
    return true;
  }

  const nextActiveCell = {
    row: nextRow,
    col: context.selection.activeCell.col,
  };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}

export function showHiddenRows(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { cols } = context.engine.getState().config;
  const rowBounds = getWholeRowSelectionBounds(context);
  if (!rowBounds) return false;

  const segments = getAdjacentHiddenSegments(
    context,
    "row",
    rowBounds.topLeft.row,
    rowBounds.bottomRight.row,
    "manual",
  );
  if (segments.length === 0) return false;

  let shown = false;
  context.withDocumentHistory(() => {
    for (const segment of segments) {
      shown = context.engine.showRows(
        context.activeSheetId,
        segment.start,
        segment.count,
      ) || shown;
    }
  });
  if (!shown) return false;

  context.setSelectionFocus({ row: rowBounds.topLeft.row, col: 0 });
  context.setSelection(context.buildSelectionState(
    { row: rowBounds.topLeft.row, col: 0 },
    { row: rowBounds.bottomRight.row, col: cols - 1 },
  ));
  return true;
}

export function hideColumns(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { rows } = context.engine.getState().config;
  const columnBounds = getWholeColumnSelectionBounds(context);
  const startCol = columnBounds?.topLeft.col ?? context.selection.activeCell.col;
  const columnCount = columnBounds ? columnBounds.bottomRight.col - columnBounds.topLeft.col + 1 : 1;
  let hidden = false;
  context.withDocumentHistory(() => {
    hidden = context.engine.hideColumns(context.activeSheetId, startCol, columnCount);
  });
  if (!hidden) return false;

  const nextCol = findNearestVisibleAxisIndex(context, "column", startCol);
  if (columnBounds) {
    context.setSelectionFocus({ row: 0, col: nextCol });
    context.setSelection(context.buildSelectionState(
      { row: 0, col: nextCol },
      { row: rows - 1, col: nextCol },
    ));
    return true;
  }

  const nextActiveCell = {
    row: context.selection.activeCell.row,
    col: nextCol,
  };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}

export function showHiddenColumns(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { rows } = context.engine.getState().config;
  const columnBounds = getWholeColumnSelectionBounds(context);
  if (!columnBounds) return false;

  const segments = getAdjacentHiddenSegments(
    context,
    "column",
    columnBounds.topLeft.col,
    columnBounds.bottomRight.col,
    "manual",
  );
  if (segments.length === 0) return false;

  let shown = false;
  context.withDocumentHistory(() => {
    for (const segment of segments) {
      shown = context.engine.showColumns(
        context.activeSheetId,
        segment.start,
        segment.count,
      ) || shown;
    }
  });
  if (!shown) return false;

  context.setSelectionFocus({ row: 0, col: columnBounds.topLeft.col });
  context.setSelection(context.buildSelectionState(
    { row: 0, col: columnBounds.topLeft.col },
    { row: rows - 1, col: columnBounds.bottomRight.col },
  ));
  return true;
}

function getOutlineSelection(
  context: StructuralActionContext,
  axis: Axis,
): { start: number; count: number } {
  const bounds = axis === "row"
    ? getWholeRowSelectionBounds(context)
    : getWholeColumnSelectionBounds(context);
  const start = bounds
    ? axis === "row" ? bounds.topLeft.row : bounds.topLeft.col
    : axis === "row"
      ? context.selection.activeCell.row
      : context.selection.activeCell.col;
  const end = bounds
    ? axis === "row" ? bounds.bottomRight.row : bounds.bottomRight.col
    : start;
  return { start, count: end - start + 1 };
}

export function groupRows(context: StructuralActionContext): boolean {
  if (context.blocked) return false;
  const { start, count } = getOutlineSelection(context, "row");
  return context.withDocumentHistoryResult(
    () => context.engine.groupRows(context.activeSheetId, start, count),
    Boolean,
  );
}

export function groupColumns(context: StructuralActionContext): boolean {
  if (context.blocked) return false;
  const { start, count } = getOutlineSelection(context, "column");
  return context.withDocumentHistoryResult(
    () => context.engine.groupColumns(context.activeSheetId, start, count),
    Boolean,
  );
}

export function ungroupRows(context: StructuralActionContext): boolean {
  if (context.blocked) return false;
  const { start, count } = getOutlineSelection(context, "row");
  return context.withDocumentHistoryResult(
    () => context.engine.ungroupRows(context.activeSheetId, start, count),
    Boolean,
  );
}

export function ungroupColumns(context: StructuralActionContext): boolean {
  if (context.blocked) return false;
  const { start, count } = getOutlineSelection(context, "column");
  return context.withDocumentHistoryResult(
    () => context.engine.ungroupColumns(context.activeSheetId, start, count),
    Boolean,
  );
}

export function setOutlineGroupCollapsed(
  context: StructuralActionContext,
  axis: Axis,
  groupId: string,
  collapsed: boolean,
): boolean {
  if (context.blocked) return false;
  const changed = context.withDocumentHistoryResult(
    () => context.engine.setOutlineGroupCollapsed(
      context.activeSheetId,
      axis,
      groupId,
      collapsed,
    ),
    Boolean,
  );
  if (!changed || !collapsed) return changed;
  reconcileSelectionAfterOutlineCollapse(context, axis);
  return true;
}

export function setOutlineLevel(
  context: StructuralActionContext,
  axis: Axis,
  level: number,
): boolean {
  if (context.blocked) return false;
  const changed = context.withDocumentHistoryResult(
    () => context.engine.setOutlineLevel(context.activeSheetId, axis, level),
    Boolean,
  );
  if (!changed) return false;
  reconcileSelectionAfterOutlineCollapse(context, axis);
  return true;
}

function reconcileSelectionAfterOutlineCollapse(
  context: StructuralActionContext,
  axis: Axis,
): void {

  const selectedIndex = axis === "row"
    ? context.selection.activeCell.row
    : context.selection.activeCell.col;
  if (!getHiddenAxisMap(context, axis)[selectedIndex]) return;

  const visibleIndex = findNearestVisibleAxisIndex(context, axis, selectedIndex);
  const { rows, cols } = context.engine.getState().config;
  if (axis === "row" && getWholeRowSelectionBounds(context)) {
    context.setSelectionFocus({ row: visibleIndex, col: 0 });
    context.setSelection(context.buildSelectionState(
      { row: visibleIndex, col: 0 },
      { row: visibleIndex, col: cols - 1 },
    ));
    return;
  }
  if (axis === "column" && getWholeColumnSelectionBounds(context)) {
    context.setSelectionFocus({ row: 0, col: visibleIndex });
    context.setSelection(context.buildSelectionState(
      { row: 0, col: visibleIndex },
      { row: rows - 1, col: visibleIndex },
    ));
    return;
  }

  const nextActiveCell = axis === "row"
    ? { row: visibleIndex, col: context.selection.activeCell.col }
    : { row: context.selection.activeCell.row, col: visibleIndex };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
}

export function insertRowsAbove(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { cols } = context.engine.getState().config;
  const selectionBounds = getSingleSelectionBounds(context);
  const rowBounds = getWholeRowSelectionBounds(context);
  const startRow = selectionBounds?.topLeft.row ?? context.selection.activeCell.row;
  const rowCount = selectionBounds
    ? selectionBounds.bottomRight.row - selectionBounds.topLeft.row + 1
    : 1;
  const inserted = context.withDocumentHistoryResult(
    () => context.engine.insertRows(context.activeSheetId, startRow, rowCount),
  );
  if (!inserted) return false;

  if (rowBounds) {
    context.setSelectionFocus({ row: startRow, col: 0 });
    context.setSelection(context.buildSelectionState(
      { row: startRow, col: 0 },
      { row: Math.min(startRow + rowCount - 1, context.engine.getState().config.rows - 1), col: cols - 1 },
    ));
    return true;
  }

  const nextActiveCell = { row: startRow, col: context.selection.activeCell.col };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}

export function insertRowsBelow(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { rows, cols } = context.engine.getState().config;
  const selectionBounds = getSingleSelectionBounds(context);
  const rowBounds = getWholeRowSelectionBounds(context);
  const anchorRow = selectionBounds?.bottomRight.row ?? context.selection.activeCell.row;
  const rowCount = selectionBounds
    ? selectionBounds.bottomRight.row - selectionBounds.topLeft.row + 1
    : 1;
  const startRow = Math.min(anchorRow + 1, rows - 1);
  const inserted = context.withDocumentHistoryResult(
    () => context.engine.insertRows(context.activeSheetId, startRow, rowCount),
  );
  if (!inserted) return false;

  if (rowBounds) {
    context.setSelectionFocus({ row: startRow, col: 0 });
    context.setSelection(context.buildSelectionState(
      { row: startRow, col: 0 },
      { row: Math.min(startRow + rowCount - 1, rows - 1), col: cols - 1 },
    ));
    return true;
  }

  const nextActiveCell = { row: startRow, col: context.selection.activeCell.col };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}

export function deleteRows(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { rows, cols } = context.engine.getState().config;
  const selectionBounds = getSingleSelectionBounds(context);
  const rowBounds = getWholeRowSelectionBounds(context);
  const startRow = selectionBounds?.topLeft.row ?? context.selection.activeCell.row;
  const rowCount = selectionBounds
    ? selectionBounds.bottomRight.row - selectionBounds.topLeft.row + 1
    : 1;
  const deleted = context.withDocumentHistoryResult(
    () => context.engine.deleteRows(context.activeSheetId, startRow, rowCount),
  );
  if (!deleted) return false;

  if (rowBounds) {
    context.setSelectionFocus({ row: startRow, col: 0 });
    context.setSelection(context.buildSelectionState(
      { row: Math.min(startRow, rows - 1), col: 0 },
      {
        row: Math.min(startRow + rowCount - 1, rows - 1),
        col: cols - 1,
      },
    ));
    return true;
  }

  const nextActiveCell = {
    row: Math.min(startRow, rows - 1),
    col: context.selection.activeCell.col,
  };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}

export function insertColumnsLeft(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { rows } = context.engine.getState().config;
  const selectionBounds = getSingleSelectionBounds(context);
  const columnBounds = getWholeColumnSelectionBounds(context);
  const startCol = selectionBounds?.topLeft.col ?? context.selection.activeCell.col;
  const columnCount = selectionBounds
    ? selectionBounds.bottomRight.col - selectionBounds.topLeft.col + 1
    : 1;
  const inserted = context.withDocumentHistoryResult(
    () => context.engine.insertColumns(context.activeSheetId, startCol, columnCount),
  );
  if (!inserted) return false;

  if (columnBounds) {
    context.setSelectionFocus({ row: 0, col: startCol });
    context.setSelection(context.buildSelectionState(
      { row: 0, col: startCol },
      { row: rows - 1, col: Math.min(startCol + columnCount - 1, context.engine.getState().config.cols - 1) },
    ));
    return true;
  }

  const nextActiveCell = { row: context.selection.activeCell.row, col: startCol };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}

export function insertColumnsRight(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { rows, cols } = context.engine.getState().config;
  const selectionBounds = getSingleSelectionBounds(context);
  const columnBounds = getWholeColumnSelectionBounds(context);
  const anchorCol = selectionBounds?.bottomRight.col ?? context.selection.activeCell.col;
  const columnCount = selectionBounds
    ? selectionBounds.bottomRight.col - selectionBounds.topLeft.col + 1
    : 1;
  const startCol = Math.min(anchorCol + 1, cols - 1);
  const inserted = context.withDocumentHistoryResult(
    () => context.engine.insertColumns(context.activeSheetId, startCol, columnCount),
  );
  if (!inserted) return false;

  if (columnBounds) {
    context.setSelectionFocus({ row: 0, col: startCol });
    context.setSelection(context.buildSelectionState(
      { row: 0, col: startCol },
      { row: rows - 1, col: Math.min(startCol + columnCount - 1, cols - 1) },
    ));
    return true;
  }

  const nextActiveCell = { row: context.selection.activeCell.row, col: startCol };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}

export function deleteColumns(context: StructuralActionContext): boolean {
  if (context.blocked) return false;

  const { rows, cols } = context.engine.getState().config;
  const selectionBounds = getSingleSelectionBounds(context);
  const columnBounds = getWholeColumnSelectionBounds(context);
  const startCol = selectionBounds?.topLeft.col ?? context.selection.activeCell.col;
  const columnCount = selectionBounds
    ? selectionBounds.bottomRight.col - selectionBounds.topLeft.col + 1
    : 1;
  const deleted = context.withDocumentHistoryResult(
    () => context.engine.deleteColumns(context.activeSheetId, startCol, columnCount),
  );
  if (!deleted) return false;

  if (columnBounds) {
    context.setSelectionFocus({ row: 0, col: startCol });
    context.setSelection(context.buildSelectionState(
      { row: 0, col: Math.min(startCol, cols - 1) },
      {
        row: rows - 1,
        col: Math.min(startCol + columnCount - 1, cols - 1),
      },
    ));
    return true;
  }

  const nextActiveCell = {
    row: context.selection.activeCell.row,
    col: Math.min(startCol, cols - 1),
  };
  context.setSelectionFocus(nextActiveCell);
  context.setSelection(context.buildSelectionState(nextActiveCell, nextActiveCell));
  return true;
}
