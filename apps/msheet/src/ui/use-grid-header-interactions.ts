import {
  useCallback,
  useEffect,
  useMemo,
  useRef,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  createGridHeaderController,
  type GridHeaderController as RendererGridHeaderController,
  type GridHeaderInteractionActions,
  type GridHeaderSelectionDragIntent,
} from "./spreadsheet-ui-renderer";
import type { GridInteractionResolver } from "./use-grid-interaction-resolver";
import { useGridHeaderContextMenuStoreBridge } from "./use-grid-header-context-menu-store-bridge";
import { useGridHeaderDragStoreBridge } from "./use-grid-header-drag-store-bridge";
import { useGridHeaderSelectionStoreBridge } from "./use-grid-header-selection-store-bridge";

export interface GridHeaderResizeController {
  onColumnResizeAutoFit: (col: number) => void;
  onColumnResizeStart: (col: number, startClientX: number, startWidth: number) => void;
  onRowResizeAutoFit: (row: number) => void;
  onRowResizeStart: (row: number, startClientY: number, startHeight: number) => void;
}

interface UseGridHeaderInteractionsOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  interactionResolver: GridInteractionResolver;
  rows: number;
  cols: number;
  onOpenContextMenu: (state: GridContextMenuState) => void;
  resizeController: GridHeaderResizeController;
}

export type GridHeaderController = RendererGridHeaderController<ReactMouseEvent<HTMLDivElement>, MouseEvent>;

export function useGridHeaderInteractions({
  gridRef,
  interactionResolver,
  rows,
  cols,
  onOpenContextMenu,
  resizeController,
}: UseGridHeaderInteractionsOptions): GridHeaderController {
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

  const applyHeaderDragIntent = useCallback((intent: GridHeaderSelectionDragIntent | null) => {
    if (!intent) return;

    if (intent.kind === "extend-column-header-selection") {
      extendColumnHeaderSelection(intent.col);
      return;
    }

    extendRowHeaderSelection(intent.row);
  }, [extendColumnHeaderSelection, extendRowHeaderSelection]);

  const openColumnHeaderContextMenu = useCallback<GridHeaderInteractionActions["openColumnContextMenu"]>(({
    clientX,
    clientY,
    col,
  }) => {
    if (!headerContextMenuStore.prepareColumnHeaderContextMenu(col, rows)) return;
    gridRef.current?.focus();

    onOpenContextMenu({ x: clientX, y: clientY, kind: "column" });
  }, [gridRef, headerContextMenuStore, onOpenContextMenu, rows]);

  const openRowHeaderContextMenu = useCallback<GridHeaderInteractionActions["openRowContextMenu"]>(({
    clientX,
    clientY,
    row,
  }) => {
    if (!headerContextMenuStore.prepareRowHeaderContextMenu(row, cols)) return;
    gridRef.current?.focus();

    onOpenContextMenu({ x: clientX, y: clientY, kind: "row" });
  }, [cols, gridRef, headerContextMenuStore, onOpenContextMenu]);

  const selectAllHeaders = useCallback(() => {
    if (!headerSelectionStore.selectAllHeaders(rows, cols)) return;
    gridRef.current?.focus();
  }, [cols, gridRef, headerSelectionStore, rows]);

  const setHeaderCursor = useCallback<GridHeaderInteractionActions["setCursor"]>((cursor) => {
    const grid = gridRef.current;
    if (!grid) return;

    grid.style.cursor = cursor ?? "";
  }, [gridRef]);

  const resizeColumnHeader = useCallback<GridHeaderInteractionActions["resizeColumn"]>(({
    col,
    startClientX,
    startWidth,
  }) => {
    resizeController.onColumnResizeStart(col, startClientX, startWidth);
  }, [resizeController]);

  const resizeRowHeader = useCallback<GridHeaderInteractionActions["resizeRow"]>(({
    row,
    startClientY,
    startHeight,
  }) => {
    resizeController.onRowResizeStart(row, startClientY, startHeight);
  }, [resizeController]);

  const headerInteractionActions = useMemo<GridHeaderInteractionActions>(() => ({
    autofitColumn: ({ col }) => {
      resizeController.onColumnResizeAutoFit(col);
    },
    autofitRow: ({ row }) => {
      resizeController.onRowResizeAutoFit(row);
    },
    openColumnContextMenu: openColumnHeaderContextMenu,
    openRowContextMenu: openRowHeaderContextMenu,
    resizeColumn: resizeColumnHeader,
    resizeRow: resizeRowHeader,
    selectAll: selectAllHeaders,
    selectColumn: ({ additive, col, shift }) => {
      return selectColumnHeader(col, shift, additive);
    },
    selectRow: ({ additive, row, shift }) => {
      return selectRowHeader(row, shift, additive);
    },
    setCursor: setHeaderCursor,
  }), [
    openColumnHeaderContextMenu,
    openRowHeaderContextMenu,
    resizeColumnHeader,
    resizeController,
    resizeRowHeader,
    selectColumnHeader,
    selectAllHeaders,
    selectRowHeader,
    setHeaderCursor,
  ]);

  const headerControllerContextRef = useRef({
    applyHeaderDragIntent,
    headerInteractionActions,
    interactionResolver,
  });
  headerControllerContextRef.current = {
    applyHeaderDragIntent,
    headerInteractionActions,
    interactionResolver,
  };

  const headerController = useMemo<GridHeaderController>(
    () => createGridHeaderController<ReactMouseEvent<HTMLDivElement>, MouseEvent>({
      getActions: () => headerControllerContextRef.current.headerInteractionActions,
      getInteractionResolver: () => headerControllerContextRef.current.interactionResolver,
      onSelectionDragIntent: (intent) => {
        headerControllerContextRef.current.applyHeaderDragIntent(intent);
      },
    }),
    [],
  );

  useEffect(() => {
    document.addEventListener("mousemove", headerController.onWindowMouseMove);
    document.addEventListener("mouseup", headerController.onWindowMouseUp);
    window.addEventListener("blur", headerController.onWindowBlur);

    return () => {
      document.removeEventListener("mousemove", headerController.onWindowMouseMove);
      document.removeEventListener("mouseup", headerController.onWindowMouseUp);
      window.removeEventListener("blur", headerController.onWindowBlur);
    };
  }, [
    headerController,
  ]);

  return headerController;
}
