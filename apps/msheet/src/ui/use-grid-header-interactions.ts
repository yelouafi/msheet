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
  type AxisHeaderRenderPane,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import {
  getCellAtSheetPoint,
  type GridLayoutMetrics,
  type LayoutRect,
} from "./spreadsheet-ui-layout";
import { useGridHeaderContextMenuStoreBridge } from "./use-grid-header-context-menu-store-bridge";
import { useGridHeaderDragStoreBridge } from "./use-grid-header-drag-store-bridge";
import { useGridHeaderSelectionStoreBridge } from "./use-grid-header-selection-store-bridge";

type HeaderDragAxis = "column" | "row";
type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type RowResizeStartHandler = (row: number, startClientY: number, startHeight: number) => void;

const HEADER_RESIZE_HIT_SLOP = 4;

export { isWholeColumnSelected, isWholeRowSelected } from "./grid-header-selection";

interface UseGridHeaderInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  rows: number;
  cols: number;
  onOpenContextMenu: (state: GridContextMenuState) => void;
  onColumnResizeStart: ColumnResizeStartHandler;
  onColumnResizeAutoFit: (col: number) => void;
  onRowResizeStart: RowResizeStartHandler;
  onRowResizeAutoFit: (row: number) => void;
}

export interface GridHeaderRootHandlers {
  onContextMenu: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onDoubleClick: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onMouseDown: (event: ReactMouseEvent<HTMLDivElement>) => void;
  onMouseLeave: () => void;
  onMouseMove: (event: ReactMouseEvent<HTMLDivElement>) => void;
}

type HeaderHit =
  | { kind: "corner" }
  | { kind: "column"; col: number; resizeCol: number | null; resizeWidth: number }
  | { kind: "row"; row: number; resizeHeight: number; resizeRow: number | null };

interface LocalGridPoint {
  x: number;
  y: number;
}

export function useGridHeaderInteractions({
  gridRef,
  layout,
  renderTransaction,
  rows,
  cols,
  onOpenContextMenu,
  onColumnResizeStart,
  onColumnResizeAutoFit,
  onRowResizeStart,
  onRowResizeAutoFit,
}: UseGridHeaderInteractionsOptions): {
  rootHeaderHandlers: GridHeaderRootHandlers;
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

  const selectAllHeaders = useCallback(() => {
    headerDragAxis.current = null;

    if (!headerSelectionStore.selectAllHeaders(rows, cols)) return;
    gridRef.current?.focus();
  }, [cols, gridRef, headerSelectionStore, rows]);

  const getHeaderHit = useCallback((event: ReactMouseEvent<HTMLDivElement>): HeaderHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    const point = getLocalGridPoint(grid, event.clientX, event.clientY);
    if (isPointInsideRect(point, renderTransaction.cornerHeaderRect)) {
      return { kind: "corner" };
    }

    const columnPane = findHeaderPane(renderTransaction.columnHeaderPanes, point);
    if (columnPane) {
      const sheetOffset = getCurrentAxisSheetOffset(columnPane, grid, renderTransaction);
      const sheetX = sheetOffset + point.x - columnPane.viewportRect.left;
      const col = getCellAtSheetPoint(layout, sheetX, 0)?.col ?? null;
      if (col === null) return null;

      const resizeCol = findAxisResizeTarget(
        layout.columnBoundaries,
        sheetOffset,
        point.x,
        columnPane.viewportRect.left,
      );

      return {
        kind: "column",
        col,
        resizeCol,
        resizeWidth: resizeCol === null ? 0 : getAxisItemSize(layout.columnBoundaries, resizeCol),
      };
    }

    const rowPane = findHeaderPane(renderTransaction.rowHeaderPanes, point);
    if (rowPane) {
      const sheetOffset = getCurrentAxisSheetOffset(rowPane, grid, renderTransaction);
      const sheetY = sheetOffset + point.y - rowPane.viewportRect.top;
      const row = getCellAtSheetPoint(layout, 0, sheetY)?.row ?? null;
      if (row === null) return null;

      const resizeRow = findAxisResizeTarget(
        layout.rowBoundaries,
        sheetOffset,
        point.y,
        rowPane.viewportRect.top,
      );

      return {
        kind: "row",
        resizeHeight: resizeRow === null ? 0 : getAxisItemSize(layout.rowBoundaries, resizeRow),
        resizeRow,
        row,
      };
    }

    return null;
  }, [gridRef, layout, renderTransaction]);

  const setResizeCursor = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const grid = gridRef.current;
    if (!grid) return;

    const hit = getHeaderHit(event);
    if (hit?.kind === "column" && hit.resizeCol !== null) {
      grid.style.cursor = "col-resize";
      return;
    }
    if (hit?.kind === "row" && hit.resizeRow !== null) {
      grid.style.cursor = "row-resize";
      return;
    }

    grid.style.cursor = "";
  }, [getHeaderHit, gridRef]);

  const clearResizeCursor = useCallback(() => {
    const grid = gridRef.current;
    if (grid) {
      grid.style.cursor = "";
    }
  }, [gridRef]);

  const onRootMouseDown = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;

    const hit = getHeaderHit(event);
    if (!hit) return;

    event.preventDefault();
    event.stopPropagation();

    if (hit.kind === "corner") {
      selectAllHeaders();
      return;
    }

    if (hit.kind === "column") {
      if (hit.resizeCol !== null) {
        headerDragAxis.current = null;
        onColumnResizeStart(hit.resizeCol, event.clientX, hit.resizeWidth);
        return;
      }

      onColumnHeaderSelect(hit.col, event.shiftKey, event.metaKey || event.ctrlKey);
      return;
    }

    if (hit.resizeRow !== null) {
      headerDragAxis.current = null;
      onRowResizeStart(hit.resizeRow, event.clientY, hit.resizeHeight);
      return;
    }

    onRowHeaderSelect(hit.row, event.shiftKey, event.metaKey || event.ctrlKey);
  }, [
    getHeaderHit,
    onColumnHeaderSelect,
    onColumnResizeStart,
    onRowHeaderSelect,
    onRowResizeStart,
    selectAllHeaders,
  ]);

  const onRootDoubleClick = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const hit = getHeaderHit(event);
    if (!hit) return;

    if (hit.kind === "column" && hit.resizeCol !== null) {
      event.preventDefault();
      event.stopPropagation();
      onColumnResizeAutoFit(hit.resizeCol);
      return;
    }

    if (hit.kind === "row" && hit.resizeRow !== null) {
      event.preventDefault();
      event.stopPropagation();
      onRowResizeAutoFit(hit.resizeRow);
    }
  }, [getHeaderHit, onColumnResizeAutoFit, onRowResizeAutoFit]);

  const onRootContextMenu = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const hit = getHeaderHit(event);
    if (!hit || hit.kind === "corner") return;

    event.stopPropagation();

    if (hit.kind === "column") {
      onColumnHeaderContextMenu(hit.col, event);
      return;
    }

    onRowHeaderContextMenu(hit.row, event);
  }, [getHeaderHit, onColumnHeaderContextMenu, onRowHeaderContextMenu]);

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
    rootHeaderHandlers: {
      onContextMenu: onRootContextMenu,
      onDoubleClick: onRootDoubleClick,
      onMouseDown: onRootMouseDown,
      onMouseLeave: clearResizeCursor,
      onMouseMove: setResizeCursor,
    },
  };
}

function getLocalGridPoint(grid: HTMLDivElement, clientX: number, clientY: number): LocalGridPoint {
  const rect = grid.getBoundingClientRect();
  return {
    x: clientX - rect.left,
    y: clientY - rect.top,
  };
}

function isPointInsideRect(point: LocalGridPoint, rect: LayoutRect): boolean {
  return (
    point.x >= rect.left &&
    point.y >= rect.top &&
    point.x < rect.left + rect.width &&
    point.y < rect.top + rect.height
  );
}

function findHeaderPane(
  panes: AxisHeaderRenderPane[],
  point: LocalGridPoint,
): AxisHeaderRenderPane | null {
  return panes.find((pane) => isPointInsideRect(point, pane.viewportRect)) ?? null;
}

function getCurrentAxisSheetOffset(
  pane: AxisHeaderRenderPane,
  grid: HTMLDivElement,
  renderTransaction: GridRenderTransaction,
): number {
  if (pane.frozen) return 0;

  return pane.axis === "column"
    ? grid.scrollLeft + renderTransaction.freeze.width
    : grid.scrollTop + renderTransaction.freeze.height;
}

function findAxisResizeTarget(
  boundaries: number[],
  sheetOffset: number,
  viewportCoordinate: number,
  viewportStart: number,
): number | null {
  const line = findFirstBoundaryAtOrAfter(
    boundaries,
    sheetOffset + viewportCoordinate - viewportStart,
  );
  const candidates = [line - 1, line, line + 1];
  const seen = new Set<number>();

  for (const candidate of candidates) {
    if (seen.has(candidate)) continue;
    seen.add(candidate);

    if (candidate <= 0 || candidate >= boundaries.length) continue;

    const boundary = boundaries[candidate];
    const previousBoundary = boundaries[candidate - 1];
    if (boundary === undefined || previousBoundary === undefined || boundary <= previousBoundary) {
      continue;
    }

    const viewportBoundary = viewportStart + boundary - sheetOffset;
    if (Math.abs(viewportCoordinate - viewportBoundary) <= HEADER_RESIZE_HIT_SLOP) {
      return candidate - 1;
    }
  }

  return null;
}

function findFirstBoundaryAtOrAfter(boundaries: number[], sheetCoordinate: number): number {
  let low = 1;
  let high = boundaries.length - 1;

  while (low < high) {
    const mid = Math.floor((low + high) / 2);
    if ((boundaries[mid] ?? 0) < sheetCoordinate) {
      low = mid + 1;
    } else {
      high = mid;
    }
  }

  return low;
}

function getAxisItemSize(boundaries: number[], index: number): number {
  const start = boundaries[index] ?? 0;
  const end = boundaries[index + 1] ?? start;
  return Math.max(0, end - start);
}
