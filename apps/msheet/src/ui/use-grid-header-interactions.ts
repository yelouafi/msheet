import {
  useCallback,
  useEffect,
  useRef,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import type { GridContextMenuKind } from "./GridContextMenu";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import { normalizeBounds, type SelectionState } from "./spreadsheet-ui-session";
import { getCellAtSheetPoint, type GridLayoutMetrics } from "./spreadsheet-ui-layout";

type HeaderDragAxis = "column" | "row";

interface GridContextMenuState {
  x: number;
  y: number;
  kind: GridContextMenuKind;
}

interface UseGridHeaderInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  rows: number;
  cols: number;
  onOpenContextMenu: (state: GridContextMenuState) => void;
}

export function isWholeRowSelected(selection: SelectionState, row: number, cols: number): boolean {
  return selection.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return (
      bounds.topLeft.col === 0
      && bounds.bottomRight.col === cols - 1
      && row >= bounds.topLeft.row
      && row <= bounds.bottomRight.row
    );
  });
}

export function isWholeColumnSelected(selection: SelectionState, col: number, rows: number): boolean {
  return selection.ranges.some((range) => {
    const bounds = normalizeBounds(range);
    return (
      bounds.topLeft.row === 0
      && bounds.bottomRight.row === rows - 1
      && col >= bounds.topLeft.col
      && col <= bounds.bottomRight.col
    );
  });
}

export function useGridHeaderInteractions({
  gridRef,
  layout,
  rows,
  cols,
  onOpenContextMenu,
}: UseGridHeaderInteractionsOptions): {
  onColumnHeaderSelect: (col: number, shift: boolean, additive: boolean) => void;
  onRowHeaderSelect: (row: number, shift: boolean, additive: boolean) => void;
  onColumnHeaderContextMenu: (col: number, event: ReactMouseEvent<HTMLDivElement>) => void;
  onRowHeaderContextMenu: (row: number, event: ReactMouseEvent<HTMLDivElement>) => void;
  onCornerHeaderMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
} {
  const headerDragAxis = useRef<HeaderDragAxis | null>(null);

  const getColumnHeaderFromPoint = useCallback((clientX: number, clampToGrid: boolean = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    const rect = grid.getBoundingClientRect();
    const x = clientX - rect.left - ROW_HEADER_WIDTH + grid.scrollLeft;
    return getCellAtSheetPoint(layout, x, 0, clampToGrid)?.col ?? null;
  }, [gridRef, layout]);

  const getRowHeaderFromPoint = useCallback((clientY: number, clampToGrid: boolean = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    const rect = grid.getBoundingClientRect();
    const y = clientY - rect.top - COL_HEADER_HEIGHT + grid.scrollTop;
    return getCellAtSheetPoint(layout, 0, y, clampToGrid)?.row ?? null;
  }, [gridRef, layout]);

  const selectColumnHeader = useCallback((col: number, shift: boolean, additive: boolean) => {
    const state = useSpreadsheetStore.getState();
    if (state.isFormulaMode()) return false;

    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    if (shift) {
      const anchorCol = nextState.selection.activeCell.col;
      nextState.setSelection(
        { row: 0, col: anchorCol },
        { row: rows - 1, col },
      );
    } else if (additive) {
      nextState.addSelectionRange(
        { row: 0, col },
        { row: rows - 1, col },
      );
    } else {
      nextState.setSelection(
        { row: 0, col },
        { row: rows - 1, col },
      );
    }
    nextState.focusGrid();
    gridRef.current?.focus();
    return true;
  }, [gridRef, rows]);

  const selectRowHeader = useCallback((row: number, shift: boolean, additive: boolean) => {
    const state = useSpreadsheetStore.getState();
    if (state.isFormulaMode()) return false;

    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    if (shift) {
      const anchorRow = nextState.selection.activeCell.row;
      nextState.setSelection(
        { row: anchorRow, col: 0 },
        { row, col: cols - 1 },
      );
    } else if (additive) {
      nextState.addSelectionRange(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    } else {
      nextState.setSelection(
        { row, col: 0 },
        { row, col: cols - 1 },
      );
    }
    nextState.focusGrid();
    gridRef.current?.focus();
    return true;
  }, [cols, gridRef]);

  const extendColumnHeaderSelection = useCallback((col: number) => {
    const state = useSpreadsheetStore.getState();
    state.extendSelection({ row: rows - 1, col });
    state.focusGrid();
    gridRef.current?.focus();
  }, [gridRef, rows]);

  const extendRowHeaderSelection = useCallback((row: number) => {
    const state = useSpreadsheetStore.getState();
    state.extendSelection({ row, col: cols - 1 });
    state.focusGrid();
    gridRef.current?.focus();
  }, [cols, gridRef]);

  const onColumnHeaderSelect = useCallback((col: number, shift: boolean, additive: boolean) => {
    if (!selectColumnHeader(col, shift, additive)) return;
    headerDragAxis.current = "column";
  }, [selectColumnHeader]);

  const onRowHeaderSelect = useCallback((row: number, shift: boolean, additive: boolean) => {
    if (!selectRowHeader(row, shift, additive)) return;
    headerDragAxis.current = "row";
  }, [selectRowHeader]);

  const onColumnHeaderContextMenu = useCallback((col: number, event: ReactMouseEvent<HTMLDivElement>) => {
    event.preventDefault();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) {
      return;
    }

    if (!isWholeColumnSelected(state.selection, col, rows)) {
      if (!selectColumnHeader(col, false, false)) return;
    } else {
      state.focusGrid();
      gridRef.current?.focus();
    }

    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind: "column" });
  }, [gridRef, onOpenContextMenu, rows, selectColumnHeader]);

  const onRowHeaderContextMenu = useCallback((row: number, event: ReactMouseEvent<HTMLDivElement>) => {
    event.preventDefault();

    const state = useSpreadsheetStore.getState();
    if (state.editingCell || state.isFormulaMode()) {
      return;
    }

    if (!isWholeRowSelected(state.selection, row, cols)) {
      if (!selectRowHeader(row, false, false)) return;
    } else {
      state.focusGrid();
      gridRef.current?.focus();
    }

    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind: "row" });
  }, [cols, gridRef, onOpenContextMenu, selectRowHeader]);

  const onCornerHeaderMouseDown = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;

    event.preventDefault();
    headerDragAxis.current = null;

    const state = useSpreadsheetStore.getState();
    if (state.isFormulaMode()) return;

    if (state.editingCell) {
      state.commitEdit();
    }

    const nextState = useSpreadsheetStore.getState();
    nextState.setSelection(
      { row: 0, col: 0 },
      { row: rows - 1, col: cols - 1 },
    );
    nextState.focusGrid();
    gridRef.current?.focus();
  }, [cols, gridRef, rows]);

  useEffect(() => {
    const clearHeaderDrag = () => {
      headerDragAxis.current = null;
    };

    const handleWindowMouseMove = (event: MouseEvent) => {
      const axis = headerDragAxis.current;
      if (!axis) return;

      if ((event.buttons & 1) !== 1) {
        clearHeaderDrag();
        return;
      }

      if (axis === "column") {
        const col = getColumnHeaderFromPoint(event.clientX, true);
        if (col !== null) {
          extendColumnHeaderSelection(col);
        }
        return;
      }

      const row = getRowHeaderFromPoint(event.clientY, true);
      if (row !== null) {
        extendRowHeaderSelection(row);
      }
    };

    document.addEventListener("mousemove", handleWindowMouseMove);
    document.addEventListener("mouseup", clearHeaderDrag);
    window.addEventListener("blur", clearHeaderDrag);

    return () => {
      document.removeEventListener("mousemove", handleWindowMouseMove);
      document.removeEventListener("mouseup", clearHeaderDrag);
      window.removeEventListener("blur", clearHeaderDrag);
    };
  }, [
    extendColumnHeaderSelection,
    extendRowHeaderSelection,
    getColumnHeaderFromPoint,
    getRowHeaderFromPoint,
  ]);

  return {
    onColumnHeaderSelect,
    onRowHeaderSelect,
    onColumnHeaderContextMenu,
    onRowHeaderContextMenu,
    onCornerHeaderMouseDown,
  };
}
