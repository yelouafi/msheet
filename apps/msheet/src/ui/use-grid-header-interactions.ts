import {
  useCallback,
  useEffect,
  useMemo,
  type MouseEvent as ReactMouseEvent,
  type RefObject,
} from "react";
import type { GridContextMenuState } from "./grid-context-menu-types";
import {
  createGridDragLifecycleSession,
  createGridHeaderInteractionAdapter,
  gridInteractionController,
  type GridDragLifecycleSession,
  type GridHeaderInteractionActions,
  type GridHeaderInteractionAdapter,
  type GridHeaderSelectionDragIntent,
  type GridHeaderSelectionDragModel,
  type GridHeaderSelectionDragTarget,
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
  const headerDragSession = useMemo<GridDragLifecycleSession<
    GridHeaderSelectionDragModel,
    GridHeaderSelectionDragTarget,
    null,
    null
  >>(
    () => createGridDragLifecycleSession(),
    [],
  );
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
    headerDragSession.clear();
  }, [headerDragSession]);

  const startHeaderDrag = useCallback((axis: "column" | "row") => {
    const controller = gridInteractionController.createHeaderSelectionDrag({ axis });
    headerDragSession.start(controller);
  }, [headerDragSession]);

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
    const handleWindowMouseMove = (event: MouseEvent) => {
      const model = headerDragSession.getSnapshot().model;
      if (!model) return;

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

      const snapshot = headerDragSession.update(target);
      applyHeaderDragIntent(snapshot?.model?.intent ?? null);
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
    headerDragSession,
  ]);

  return headerInteractionAdapter;
}
