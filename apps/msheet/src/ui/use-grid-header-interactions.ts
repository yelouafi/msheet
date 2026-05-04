import {
  useCallback,
  useEffect,
  useRef,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { GridContextMenuKind } from "./GridContextMenu";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import { getCellAtSheetPoint, type GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useGridHeaderStoreBridge } from "./use-grid-header-store-bridge";

type HeaderDragAxis = "column" | "row";

export { isWholeColumnSelected, isWholeRowSelected } from "./grid-header-selection";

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
  const headerStore = useGridHeaderStoreBridge();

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
    if (!headerStore.selectColumnHeader(col, rows, shift, additive)) return false;
    gridRef.current?.focus();
    return true;
  }, [gridRef, headerStore, rows]);

  const selectRowHeader = useCallback((row: number, shift: boolean, additive: boolean) => {
    if (!headerStore.selectRowHeader(row, cols, shift, additive)) return false;
    gridRef.current?.focus();
    return true;
  }, [cols, gridRef, headerStore]);

  const extendColumnHeaderSelection = useCallback((col: number) => {
    headerStore.extendColumnHeaderSelection(col, rows);
    gridRef.current?.focus();
  }, [gridRef, headerStore, rows]);

  const extendRowHeaderSelection = useCallback((row: number) => {
    headerStore.extendRowHeaderSelection(row, cols);
    gridRef.current?.focus();
  }, [cols, gridRef, headerStore]);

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

    if (!headerStore.prepareColumnHeaderContextMenu(col, rows)) return;
    gridRef.current?.focus();

    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind: "column" });
  }, [gridRef, headerStore, onOpenContextMenu, rows]);

  const onRowHeaderContextMenu = useCallback((row: number, event: ReactMouseEvent<HTMLDivElement>) => {
    event.preventDefault();

    if (!headerStore.prepareRowHeaderContextMenu(row, cols)) return;
    gridRef.current?.focus();

    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind: "row" });
  }, [cols, gridRef, headerStore, onOpenContextMenu]);

  const onCornerHeaderMouseDown = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;

    event.preventDefault();
    headerDragAxis.current = null;

    if (!headerStore.selectAllHeaders(rows, cols)) return;
    gridRef.current?.focus();
  }, [cols, gridRef, headerStore, rows]);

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
