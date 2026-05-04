import { useMemo } from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  normalizeBounds,
  type RectBounds,
  type SelectionState,
} from "./spreadsheet-ui-session";

interface UseGridContextMenuModelOptions {
  cols: number;
  hiddenColumnsKey: string;
  hiddenRowsKey: string;
  rows: number;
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

export function useGridContextMenuModel({
  cols,
  hiddenColumnsKey,
  hiddenRowsKey,
  rows,
}: UseGridContextMenuModelOptions) {
  const clipboard = useSpreadsheetStore((s) => s.clipboard);
  const clipboardMode = useSpreadsheetStore((s) => s.clipboardMode);
  const selection = useSpreadsheetStore((s) => s.selection);
  const canCreateFilter = useSpreadsheetStore((s) => s.canCreateRangeFilter());
  const canFilterByCellValue = useSpreadsheetStore((s) => s.canFilterBySelectedCellValue());
  const canClearFilter = useSpreadsheetStore((s) => s.canClearRangeFilters());
  const hiddenColumns = useMemo(
    () => JSON.parse(hiddenColumnsKey) as Record<number, boolean>,
    [hiddenColumnsKey],
  );
  const hiddenRows = useMemo(
    () => JSON.parse(hiddenRowsKey) as Record<number, boolean>,
    [hiddenRowsKey],
  );
  const rowSelectionBounds = useMemo(
    () => getWholeRowSelectionBounds(selection, cols),
    [cols, selection],
  );
  const columnSelectionBounds = useMemo(
    () => getWholeColumnSelectionBounds(selection, rows),
    [rows, selection],
  );
  const canHideRows = useMemo(
    () => rowSelectionBounds
      ? canHideAxisSelection(
          hiddenRows,
          rowSelectionBounds.topLeft.row,
          rowSelectionBounds.bottomRight.row,
          rows,
        )
      : false,
    [hiddenRows, rowSelectionBounds, rows],
  );
  const canShowHiddenRows = useMemo(
    () => rowSelectionBounds
      ? hasAdjacentHiddenAxisEntries(
          hiddenRows,
          rowSelectionBounds.topLeft.row,
          rowSelectionBounds.bottomRight.row,
          rows,
        )
      : false,
    [hiddenRows, rowSelectionBounds, rows],
  );
  const canHideColumns = useMemo(
    () => columnSelectionBounds
      ? canHideAxisSelection(
          hiddenColumns,
          columnSelectionBounds.topLeft.col,
          columnSelectionBounds.bottomRight.col,
          cols,
        )
      : false,
    [cols, columnSelectionBounds, hiddenColumns],
  );
  const canShowHiddenColumns = useMemo(
    () => columnSelectionBounds
      ? hasAdjacentHiddenAxisEntries(
          hiddenColumns,
          columnSelectionBounds.topLeft.col,
          columnSelectionBounds.bottomRight.col,
          cols,
        )
      : false,
    [cols, columnSelectionBounds, hiddenColumns],
  );

  return {
    canClearFilter,
    canCreateFilter,
    canFilterByCellValue,
    canHideColumns,
    canHideRows,
    canPasteSpecial: !!clipboard && !!clipboardMode,
    canShowHiddenColumns,
    canShowHiddenRows,
    canStructuralEdit: selection.ranges.length === 1,
  };
}
