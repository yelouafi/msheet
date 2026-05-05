import { useCallback, useEffect, useRef } from "react";
import { getCellFromClientPoint, useActiveSheetLayoutMetrics } from "./layout/sheet-layout";
import { useGridWindow } from "./layout/use-grid-window";
import type { CellCoord } from "./spreadsheet-ui-session";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
import { useGridHeaderInteractions } from "./use-grid-header-interactions";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridResize } from "./use-grid-resize";
import { useGridStoreBridge } from "./use-grid-store-bridge";

export function useGridController() {
  const {
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
    cols,
    editingCell,
    resolveMeasuredDisplay,
    rows,
  } = useGridStoreBridge();
  const gridRef = useRef<HTMLDivElement>(null);
  const layout = useActiveSheetLayoutMetrics();
  const fontVersion = useDocumentFontVersion();
  const {
    closeContextMenu,
    contextMenu,
    openContextMenu,
  } = useGridContextMenuController();
  const gridKeyboardClipboardHandlers = useGridKeyboardClipboardHandlers({
    gridRef,
    onCloseContextMenu: closeContextMenu,
  });
  const {
    resizePreview,
    onColumnResizeStart: handleColumnResizeStart,
    onColumnResizeAutoFit: handleColumnResizeAutoFit,
    onRowResizeStart: handleRowResizeStart,
    onRowResizeAutoFit: handleRowResizeAutoFit,
  } = useGridResize({
    layout,
    rows,
    cols,
    activeSheetId,
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetMergesKey,
    fontVersion,
    resolveMeasuredDisplay,
  });

  const { viewport, visibleWindow, handleScroll: handleGridScroll } = useGridWindow({
    gridRef,
    layout,
    rows,
    cols,
  });

  const getCellFromPoint = useCallback(
    (
      clientX: number,
      clientY: number,
      clampToGrid: boolean = false,
    ): CellCoord | null => {
      const grid = gridRef.current;
      if (!grid) return null;
      return getCellFromClientPoint(layout, grid, clientX, clientY, clampToGrid);
    },
    [layout],
  );

  const {
    fillPreview,
    onFillHandleMouseDown: handleFillHandleMouseDown,
  } = useGridAutofillDrag({
    gridRef,
    getCellFromPoint,
  });
  const {
    onPointerDown: handlePointerDown,
  } = useGridPointerDrag({
    gridRef,
    getCellFromPoint,
    onCloseContextMenu: closeContextMenu,
  });
  const {
    onColumnHeaderSelect: handleColumnHeaderSelect,
    onRowHeaderSelect: handleRowHeaderSelect,
    onColumnHeaderContextMenu: handleColumnHeaderContextMenu,
    onRowHeaderContextMenu: handleRowHeaderContextMenu,
    onCornerHeaderMouseDown: handleCornerHeaderMouseDown,
  } = useGridHeaderInteractions({
    gridRef,
    layout,
    rows,
    cols,
    onOpenContextMenu: openContextMenu,
  });
  const {
    onDoubleClick: handleDoubleClick,
    onContextMenu: handleContextMenu,
  } = useGridBodyInteractions({
    gridRef,
    rows,
    cols,
    getCellFromPoint,
    onCloseContextMenu: closeContextMenu,
    onOpenContextMenu: openContextMenu,
  });

  useEffect(() => {
    if (editingCell) return;
    gridRef.current?.focus();
  }, [editingCell]);

  return {
    rootProps: {
      ref: gridRef,
      "data-testid": "grid-root",
      className: "min-w-0 flex-1 overflow-auto outline-none relative select-none",
      tabIndex: 0,
      onKeyDown: gridKeyboardClipboardHandlers.onKeyDown,
      onCopy: gridKeyboardClipboardHandlers.onCopy,
      onCut: gridKeyboardClipboardHandlers.onCut,
      onPaste: gridKeyboardClipboardHandlers.onPaste,
      onScroll: handleGridScroll,
    },
    headersProps: {
      layout,
      viewport,
      visibleWindow,
      onColumnResizeStart: handleColumnResizeStart,
      onColumnResizeAutoFit: handleColumnResizeAutoFit,
      onColumnSelect: handleColumnHeaderSelect,
      onColumnContextMenu: handleColumnHeaderContextMenu,
      onCornerMouseDown: handleCornerHeaderMouseDown,
    },
    rowHeadersProps: {
      layout,
      viewport,
      visibleWindow,
      onRowResizeStart: handleRowResizeStart,
      onRowResizeAutoFit: handleRowResizeAutoFit,
      onRowSelect: handleRowHeaderSelect,
      onRowContextMenu: handleRowHeaderContextMenu,
    },
    surfaceProps: {
      cols,
      contextMenu,
      fillPreview,
      fontVersion,
      hiddenColumnsKey: activeSheetHiddenColumnsKey,
      hiddenRowsKey: activeSheetHiddenRowsKey,
      layout,
      resolveMeasuredDisplay,
      rows,
      viewport,
      visibleWindow,
      onCloseContextMenu: closeContextMenu,
      onContextMenu: handleContextMenu,
      onDoubleClick: handleDoubleClick,
      onFillHandleMouseDown: handleFillHandleMouseDown,
      onPointerDown: handlePointerDown,
    },
    resizeOverlayProps: {
      gridRef,
      resizePreview,
    },
  };
}
