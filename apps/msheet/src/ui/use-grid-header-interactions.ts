import {
  useCallback,
  useEffect,
  useRef,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type { GridInteractionResolver } from "./use-grid-interaction-resolver";
import { useGridHeaderContextMenuStoreBridge } from "./use-grid-header-context-menu-store-bridge";
import { useGridHeaderDragStoreBridge } from "./use-grid-header-drag-store-bridge";
import { useGridHeaderSelectionStoreBridge } from "./use-grid-header-selection-store-bridge";

type HeaderDragAxis = "column" | "row";
type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type RowResizeStartHandler = (row: number, startClientY: number, startHeight: number) => void;

export { isWholeColumnSelected, isWholeRowSelected } from "./grid-header-selection";

interface UseGridHeaderInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  interactionResolver: GridInteractionResolver;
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

export function useGridHeaderInteractions({
  gridRef,
  interactionResolver,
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

  const setResizeCursor = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const grid = gridRef.current;
    if (!grid) return;

    const hit = interactionResolver.getHeaderHit(event.clientX, event.clientY);
    if (hit?.kind === "column" && hit.resizeCol !== null) {
      grid.style.cursor = "col-resize";
      return;
    }
    if (hit?.kind === "row" && hit.resizeRow !== null) {
      grid.style.cursor = "row-resize";
      return;
    }

    grid.style.cursor = "";
  }, [gridRef, interactionResolver]);

  const clearResizeCursor = useCallback(() => {
    const grid = gridRef.current;
    if (grid) {
      grid.style.cursor = "";
    }
  }, [gridRef]);

  const onRootMouseDown = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;

    const hit = interactionResolver.getHeaderHit(event.clientX, event.clientY);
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
    interactionResolver,
    onColumnHeaderSelect,
    onColumnResizeStart,
    onRowHeaderSelect,
    onRowResizeStart,
    selectAllHeaders,
  ]);

  const onRootDoubleClick = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const hit = interactionResolver.getHeaderHit(event.clientX, event.clientY);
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
  }, [interactionResolver, onColumnResizeAutoFit, onRowResizeAutoFit]);

  const onRootContextMenu = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const hit = interactionResolver.getHeaderHit(event.clientX, event.clientY);
    if (!hit || hit.kind === "corner") return;

    event.stopPropagation();

    if (hit.kind === "column") {
      onColumnHeaderContextMenu(hit.col, event);
      return;
    }

    onRowHeaderContextMenu(hit.row, event);
  }, [interactionResolver, onColumnHeaderContextMenu, onRowHeaderContextMenu]);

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
        const col = interactionResolver.getColumnHeaderFromPoint(event.clientX, true);
        if (col !== null) {
          extendColumnHeaderSelection(col);
        }
        return;
      }

      const row = interactionResolver.getRowHeaderFromPoint(event.clientY, true);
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
    interactionResolver,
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
