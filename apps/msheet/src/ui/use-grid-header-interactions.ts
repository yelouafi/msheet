import {
  useCallback,
  useEffect,
  useRef,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import {
  getSheetPointFromSurfacePoint,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import { getCellAtSheetPoint, type GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useGridHeaderContextMenuStoreBridge } from "./use-grid-header-context-menu-store-bridge";
import { useGridHeaderDragStoreBridge } from "./use-grid-header-drag-store-bridge";
import { useGridHeaderSelectionStoreBridge } from "./use-grid-header-selection-store-bridge";

type HeaderDragAxis = "column" | "row";

export { isWholeColumnSelected, isWholeRowSelected } from "./grid-header-selection";

interface UseGridHeaderInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  rows: number;
  cols: number;
  onOpenContextMenu: (state: GridContextMenuState) => void;
}

export function useGridHeaderInteractions({
  gridRef,
  layout,
  renderTransaction,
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
  const headerContextMenuStore = useGridHeaderContextMenuStoreBridge();
  const headerDragStore = useGridHeaderDragStoreBridge();
  const headerSelectionStore = useGridHeaderSelectionStoreBridge();

  const getColumnHeaderFromPoint = useCallback((clientX: number, clampToGrid: boolean = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    const rect = grid.getBoundingClientRect();
    const { x } = getSheetPointFromSurfacePoint(
      renderTransaction,
      clientX - rect.left - ROW_HEADER_WIDTH,
      0,
      {
        viewport: {
          scrollLeft: grid.scrollLeft,
          scrollTop: grid.scrollTop,
        },
      },
    );
    return getCellAtSheetPoint(layout, x, 0, clampToGrid)?.col ?? null;
  }, [gridRef, layout, renderTransaction]);

  const getRowHeaderFromPoint = useCallback((clientY: number, clampToGrid: boolean = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    const rect = grid.getBoundingClientRect();
    const { y } = getSheetPointFromSurfacePoint(
      renderTransaction,
      0,
      clientY - rect.top - COL_HEADER_HEIGHT,
      {
        viewport: {
          scrollLeft: grid.scrollLeft,
          scrollTop: grid.scrollTop,
        },
      },
    );
    return getCellAtSheetPoint(layout, 0, y, clampToGrid)?.row ?? null;
  }, [gridRef, layout, renderTransaction]);

  const selectColumnHeader = useCallback((col: number, shift: boolean, additive: boolean) => {
    if (!headerSelectionStore.selectColumnHeader(col, rows, shift, additive)) return false;
    gridRef.current?.focus();
    return true;
  }, [gridRef, headerSelectionStore, rows]);

  const selectRowHeader = useCallback((row: number, shift: boolean, additive: boolean) => {
    if (!headerSelectionStore.selectRowHeader(row, cols, shift, additive)) return false;
    gridRef.current?.focus();
    return true;
  }, [cols, gridRef, headerSelectionStore]);

  const extendColumnHeaderSelection = useCallback((col: number) => {
    headerDragStore.extendColumnHeaderSelection(col, rows);
    gridRef.current?.focus();
  }, [gridRef, headerDragStore, rows]);

  const extendRowHeaderSelection = useCallback((row: number) => {
    headerDragStore.extendRowHeaderSelection(row, cols);
    gridRef.current?.focus();
  }, [cols, gridRef, headerDragStore]);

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

    if (!headerContextMenuStore.prepareColumnHeaderContextMenu(col, rows)) return;
    gridRef.current?.focus();

    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind: "column" });
  }, [gridRef, headerContextMenuStore, onOpenContextMenu, rows]);

  const onRowHeaderContextMenu = useCallback((row: number, event: ReactMouseEvent<HTMLDivElement>) => {
    event.preventDefault();

    if (!headerContextMenuStore.prepareRowHeaderContextMenu(row, cols)) return;
    gridRef.current?.focus();

    onOpenContextMenu({ x: event.clientX, y: event.clientY, kind: "row" });
  }, [cols, gridRef, headerContextMenuStore, onOpenContextMenu]);

  const onCornerHeaderMouseDown = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;

    event.preventDefault();
    headerDragAxis.current = null;

    if (!headerSelectionStore.selectAllHeaders(rows, cols)) return;
    gridRef.current?.focus();
  }, [cols, gridRef, headerSelectionStore, rows]);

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
