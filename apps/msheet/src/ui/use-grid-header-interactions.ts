import {
  useCallback,
  useEffect,
  useRef,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  type GridHeaderSelectionDragController,
  type GridHeaderSelectionDragIntent,
  type GridHeaderSelectionDragModel,
  type GridHeaderSelectionDragTarget,
} from "./spreadsheet-ui-renderer";
import { gridInteractionController } from "./grid-interaction-controller";
import {
  resolveGridSurfaceHeaderContextMenuIntent,
  resolveGridSurfaceHeaderCursor,
  resolveGridSurfaceHeaderDoubleClickIntent,
  resolveGridSurfaceHeaderMouseDownIntent,
} from "./grid-surface-interaction-intents";
import type { GridInteractionResolver } from "./use-grid-interaction-resolver";
import { useGridHeaderContextMenuStoreBridge } from "./use-grid-header-context-menu-store-bridge";
import { useGridHeaderDragStoreBridge } from "./use-grid-header-drag-store-bridge";
import { useGridHeaderSelectionStoreBridge } from "./use-grid-header-selection-store-bridge";

type ColumnResizeStartHandler = (col: number, startClientX: number, startWidth: number) => void;
type RowResizeStartHandler = (row: number, startClientY: number, startHeight: number) => void;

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
  const headerDragController = useRef<GridHeaderSelectionDragController | null>(null);
  const headerDragModel = useRef<GridHeaderSelectionDragModel | null>(null);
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

  const clearHeaderDrag = useCallback(() => {
    headerDragController.current = null;
    headerDragModel.current = null;
  }, []);

  const startHeaderDrag = useCallback((axis: "column" | "row") => {
    const controller = gridInteractionController.createHeaderSelectionDrag({ axis });
    headerDragController.current = controller;
    headerDragModel.current = controller.start();
  }, []);

  const applyHeaderDragIntent = useCallback((intent: GridHeaderSelectionDragIntent | null) => {
    if (!intent) return;

    if (intent.kind === "extend-column-header-selection") {
      extendColumnHeaderSelection(intent.col);
      return;
    }

    extendRowHeaderSelection(intent.row);
  }, [extendColumnHeaderSelection, extendRowHeaderSelection]);

  const onColumnHeaderSelect = useCallback((col: number, shift: boolean, additive: boolean) => {
    if (!selectColumnHeader(col, shift, additive)) return;
    startHeaderDrag("column");
  }, [selectColumnHeader, startHeaderDrag]);

  const onRowHeaderSelect = useCallback((row: number, shift: boolean, additive: boolean) => {
    if (!selectRowHeader(row, shift, additive)) return;
    startHeaderDrag("row");
  }, [selectRowHeader, startHeaderDrag]);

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
    clearHeaderDrag();

    if (!headerSelectionStore.selectAllHeaders(rows, cols)) return;
    gridRef.current?.focus();
  }, [clearHeaderDrag, cols, gridRef, headerSelectionStore, rows]);

  const setResizeCursor = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const grid = gridRef.current;
    if (!grid) return;

    grid.style.cursor = resolveGridSurfaceHeaderCursor({
      clientX: event.clientX,
      clientY: event.clientY,
      interactionResolver,
    }) ?? "";
  }, [gridRef, interactionResolver]);

  const clearResizeCursor = useCallback(() => {
    const grid = gridRef.current;
    if (grid) {
      grid.style.cursor = "";
    }
  }, [gridRef]);

  const onRootMouseDown = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    if (event.button !== 0) return;

    const intent = resolveGridSurfaceHeaderMouseDownIntent({
      additive: event.metaKey || event.ctrlKey,
      clientX: event.clientX,
      clientY: event.clientY,
      interactionResolver,
      shift: event.shiftKey,
    });
    if (!intent) return;

    event.preventDefault();
    event.stopPropagation();

    switch (intent.kind) {
      case "select-all":
        selectAllHeaders();
        return;
      case "resize-column":
        clearHeaderDrag();
        onColumnResizeStart(intent.col, event.clientX, intent.startWidth);
        return;
      case "resize-row":
        clearHeaderDrag();
        onRowResizeStart(intent.row, event.clientY, intent.startHeight);
        return;
      case "select-column":
        onColumnHeaderSelect(intent.col, intent.shift, intent.additive);
        return;
      case "select-row":
        onRowHeaderSelect(intent.row, intent.shift, intent.additive);
        return;
    }
  }, [
    clearHeaderDrag,
    interactionResolver,
    onColumnHeaderSelect,
    onColumnResizeStart,
    onRowHeaderSelect,
    onRowResizeStart,
    selectAllHeaders,
  ]);

  const onRootDoubleClick = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const intent = resolveGridSurfaceHeaderDoubleClickIntent({
      clientX: event.clientX,
      clientY: event.clientY,
      interactionResolver,
    });
    if (!intent) return;

    event.preventDefault();
    event.stopPropagation();

    if (intent.kind === "autofit-column") {
      onColumnResizeAutoFit(intent.col);
      return;
    }

    onRowResizeAutoFit(intent.row);
  }, [interactionResolver, onColumnResizeAutoFit, onRowResizeAutoFit]);

  const onRootContextMenu = useCallback((event: ReactMouseEvent<HTMLDivElement>) => {
    const intent = resolveGridSurfaceHeaderContextMenuIntent({
      clientX: event.clientX,
      clientY: event.clientY,
      interactionResolver,
    });
    if (!intent) return;

    event.stopPropagation();

    if (intent.kind === "column") {
      onColumnHeaderContextMenu(intent.col, event);
      return;
    }

    onRowHeaderContextMenu(intent.row, event);
  }, [interactionResolver, onColumnHeaderContextMenu, onRowHeaderContextMenu]);

  useEffect(() => {
    const handleWindowMouseMove = (event: MouseEvent) => {
      const controller = headerDragController.current;
      const model = headerDragModel.current;
      if (!controller || !model) return;

      if ((event.buttons & 1) !== 1) {
        clearHeaderDrag();
        return;
      }

      let target: GridHeaderSelectionDragTarget | null = null;
      if (model.axis === "column") {
        const col = interactionResolver.getColumnHeaderFromPoint(event.clientX, true);
        target = col === null ? null : { axis: "column", col };
      } else {
        const row = interactionResolver.getRowHeaderFromPoint(event.clientY, true);
        target = row === null ? null : { axis: "row", row };
      }

      const nextModel = controller.update({ model, target });
      headerDragModel.current = nextModel;
      applyHeaderDragIntent(nextModel.intent);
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
    applyHeaderDragIntent,
    clearHeaderDrag,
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
