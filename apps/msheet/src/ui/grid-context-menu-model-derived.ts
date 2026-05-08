import {
  normalizeBounds,
  type RectBounds,
  type SelectionState,
} from "./spreadsheet-ui-session";

export interface GridContextMenuModel {
  canClearFilter: boolean;
  canEditTableColumns: boolean;
  canCreateFilter: boolean;
  canEditTableRows: boolean;
  canFilterByCellValue: boolean;
  canHideColumns: boolean;
  canHideRows: boolean;
  canInsertClipboardCells: boolean;
  canPasteSpecial: boolean;
  canShowHiddenColumns: boolean;
  canShowHiddenRows: boolean;
  canStructuralEdit: boolean;
  clipboardMode: "copy" | "cut" | null;
}

interface GridContextMenuModelInput {
  canClearFilter: boolean;
  canEditTableColumns: boolean;
  canCreateFilter: boolean;
  canEditTableRows: boolean;
  canFilterByCellValue: boolean;
  canInsertClipboardCells: boolean;
  canPasteSpecial: boolean;
  clipboardMode: "copy" | "cut" | null;
  cols: number;
  hiddenColumns: Record<number, boolean>;
  hiddenRows: Record<number, boolean>;
  rows: number;
  selection: SelectionState;
}

export function parseHiddenAxisMap(hiddenAxisKey: string): Record<number, boolean> {
  return JSON.parse(hiddenAxisKey) as Record<number, boolean>;
}

function getWholeRowSelectionBounds(
  selection: SelectionState,
  cols: number,
): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(selection.ranges[0]);
  return bounds.topLeft.col === 0 && bounds.bottomRight.col === cols - 1
    ? bounds
    : null;
}

function getWholeColumnSelectionBounds(
  selection: SelectionState,
  rows: number,
): RectBounds | null {
  if (selection.ranges.length !== 1) return null;

  const bounds = normalizeBounds(selection.ranges[0]);
  return bounds.topLeft.row === 0 && bounds.bottomRight.row === rows - 1
    ? bounds
    : null;
}

function countVisibleAxisEntries(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
): number {
  let visible = 0;
  for (let index = start; index <= end; index += 1) {
    if (!hiddenMap[index]) {
      visible += 1;
    }
  }
  return visible;
}

function canHideAxisSelection(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
  total: number,
): boolean {
  const visibleInSelection = countVisibleAxisEntries(hiddenMap, start, end);
  const visibleTotal = total - Object.keys(hiddenMap).length;
  return visibleInSelection > 0 && visibleTotal - visibleInSelection > 0;
}

function hasAdjacentHiddenAxisEntries(
  hiddenMap: Record<number, boolean>,
  start: number,
  end: number,
  total: number,
): boolean {
  return (start > 0 && !!hiddenMap[start - 1]) || (end < total - 1 && !!hiddenMap[end + 1]);
}

export function getGridContextMenuModel({
  canClearFilter,
  canEditTableColumns,
  canCreateFilter,
  canEditTableRows,
  canFilterByCellValue,
  canInsertClipboardCells,
  canPasteSpecial,
  clipboardMode,
  cols,
  hiddenColumns,
  hiddenRows,
  rows,
  selection,
}: GridContextMenuModelInput): GridContextMenuModel {
  const rowSelectionBounds = getWholeRowSelectionBounds(selection, cols);
  const columnSelectionBounds = getWholeColumnSelectionBounds(selection, rows);

  return {
    canClearFilter,
    canCreateFilter,
    canEditTableColumns,
    canEditTableRows,
    canFilterByCellValue,
    canHideColumns: columnSelectionBounds
      ? canHideAxisSelection(
          hiddenColumns,
          columnSelectionBounds.topLeft.col,
          columnSelectionBounds.bottomRight.col,
          cols,
        )
      : false,
    canHideRows: rowSelectionBounds
      ? canHideAxisSelection(
          hiddenRows,
          rowSelectionBounds.topLeft.row,
          rowSelectionBounds.bottomRight.row,
          rows,
        )
      : false,
    canInsertClipboardCells,
    canPasteSpecial,
    canShowHiddenColumns: columnSelectionBounds
      ? hasAdjacentHiddenAxisEntries(
          hiddenColumns,
          columnSelectionBounds.topLeft.col,
          columnSelectionBounds.bottomRight.col,
          cols,
        )
      : false,
    canShowHiddenRows: rowSelectionBounds
      ? hasAdjacentHiddenAxisEntries(
          hiddenRows,
          rowSelectionBounds.topLeft.row,
          rowSelectionBounds.bottomRight.row,
          rows,
        )
      : false,
    canStructuralEdit: selection.ranges.length === 1,
    clipboardMode,
  };
}
