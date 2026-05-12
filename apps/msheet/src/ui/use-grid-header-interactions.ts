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
  createGridHeaderInteractionAdapter,
  createGridHeaderSelectionDragAdapter,
  type GridHeaderInteractionActions,
  type GridHeaderInteractionAdapter,
  type GridHeaderSelectionDragAdapter,
  type GridHeaderSelectionDragAxis,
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

export type GridHeaderController = GridHeaderInteractionAdapter<ReactMouseEvent<HTMLDivElement>>;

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

  const headerSelectionDragContextRef = useRef({
    applyHeaderDragIntent,
    interactionResolver,
  });
  headerSelectionDragContextRef.current = {
    applyHeaderDragIntent,
    interactionResolver,
  };

  const headerSelectionDrag = useMemo<GridHeaderSelectionDragAdapter>(
    () => createGridHeaderSelectionDragAdapter({
      getInteractionResolver: () => headerSelectionDragContextRef.current.interactionResolver,
      onIntent: (intent) => {
        headerSelectionDragContextRef.current.applyHeaderDragIntent(intent);
      },
    }),
    [],
  );

  const clearHeaderDrag = useCallback(() => {
    headerSelectionDrag.clear();
  }, [headerSelectionDrag]);

  const startHeaderDrag = useCallback((axis: GridHeaderSelectionDragAxis) => {
    headerSelectionDrag.start(axis);
  }, [headerSelectionDrag]);

  const onColumnHeaderSelect = useCallback((col: number, shift: boolean, additive: boolean) => {
    if (!selectColumnHeader(col, shift, additive)) return;
    startHeaderDrag("column");
  }, [selectColumnHeader, startHeaderDrag]);

  const onRowHeaderSelect = useCallback((row: number, shift: boolean, additive: boolean) => {
    if (!selectRowHeader(row, shift, additive)) return;
    startHeaderDrag("row");
  }, [selectRowHeader, startHeaderDrag]);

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
    clearHeaderDrag();

    if (!headerSelectionStore.selectAllHeaders(rows, cols)) return;
    gridRef.current?.focus();
  }, [clearHeaderDrag, cols, gridRef, headerSelectionStore, rows]);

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
    clearHeaderDrag();
    resizeController.onColumnResizeStart(col, startClientX, startWidth);
  }, [clearHeaderDrag, resizeController]);

  const resizeRowHeader = useCallback<GridHeaderInteractionActions["resizeRow"]>(({
    row,
    startClientY,
    startHeight,
  }) => {
    clearHeaderDrag();
    resizeController.onRowResizeStart(row, startClientY, startHeight);
  }, [clearHeaderDrag, resizeController]);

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
      onColumnHeaderSelect(col, shift, additive);
    },
    selectRow: ({ additive, row, shift }) => {
      onRowHeaderSelect(row, shift, additive);
    },
    setCursor: setHeaderCursor,
  }), [
    onColumnHeaderSelect,
    onRowHeaderSelect,
    openColumnHeaderContextMenu,
    openRowHeaderContextMenu,
    resizeColumnHeader,
    resizeController,
    resizeRowHeader,
    selectAllHeaders,
    setHeaderCursor,
  ]);

  const headerInteractionAdapter = useMemo(
    () => createGridHeaderInteractionAdapter({
      actions: headerInteractionActions,
      interactionResolver,
    }),
    [
      headerInteractionActions,
      interactionResolver,
    ],
  );

  useEffect(() => {
    document.addEventListener("mousemove", headerSelectionDrag.onWindowMouseMove);
    document.addEventListener("mouseup", headerSelectionDrag.onWindowMouseUp);
    window.addEventListener("blur", headerSelectionDrag.onWindowBlur);

    return () => {
      document.removeEventListener("mousemove", headerSelectionDrag.onWindowMouseMove);
      document.removeEventListener("mouseup", headerSelectionDrag.onWindowMouseUp);
      window.removeEventListener("blur", headerSelectionDrag.onWindowBlur);
    };
  }, [
    headerSelectionDrag,
  ]);

  return headerInteractionAdapter;
}
