import { useRef, type PointerEvent as ReactPointerEvent } from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useGridWindow } from "./layout/use-grid-window";
import { useGridCellPointResolver } from "./use-grid-cell-point-resolver";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
import { useGridHeaderInteractions } from "./use-grid-header-interactions";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridResize } from "./use-grid-resize";
import { useGridRootController } from "./use-grid-root-controller";
import { useTableResizeDrag } from "./use-table-resize-drag";
import { useGridTableSelection } from "./use-grid-table-selection";
import { useGridActiveCellStoreBridge } from "./use-grid-active-cell-store-bridge";
import { useGridActiveSheetKeysStoreBridge } from "./use-grid-active-sheet-keys-store-bridge";
import { useGridDimensionsStoreBridge } from "./use-grid-dimensions-store-bridge";
import { useGridDisplayResolverStoreBridge } from "./use-grid-display-resolver-store-bridge";
import { useGridEditorStateStoreBridge } from "./use-grid-editor-state-store-bridge";
import { useGridScrollActiveCellIntoView } from "./use-grid-scroll-active-cell-into-view";
import { getFreezePaneMetrics } from "./freeze-pane-layout";
import { useActiveFreezePaneStoreBridge } from "./use-active-freeze-pane-store-bridge";

export function useGridController() {
  const {
    cols,
    rows,
  } = useGridDimensionsStoreBridge();
  const {
    activeSheetCellsKey,
    activeSheetColumnWidthsKey,
    activeSheetHiddenColumnsKey,
    activeSheetHiddenRowsKey,
    activeSheetId,
    activeSheetMergesKey,
  } = useGridActiveSheetKeysStoreBridge();
  const {
    editingCell,
  } = useGridEditorStateStoreBridge();
  const {
    activeCell,
  } = useGridActiveCellStoreBridge();
  const {
    resolveMeasuredDisplay,
  } = useGridDisplayResolverStoreBridge({
    activeSheetCellsKey,
    activeSheetId,
  });
  const gridRef = useRef<HTMLDivElement>(null);
  const layout = useActiveSheetLayoutMetrics();
  const freezePaneState = useActiveFreezePaneStoreBridge();
  const freeze = getFreezePaneMetrics(layout, freezePaneState);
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

  const {
    viewport,
    renderTransaction,
    visibleWindow,
    handleScroll: handleGridScroll,
    measureViewport,
  } = useGridWindow({
    freeze,
    gridRef,
    layout,
    rows,
    cols,
  });
  useGridScrollActiveCellIntoView({
    activeCell,
    activeSheetId,
    freeze,
    gridRef,
    layout,
    measureViewport,
  });

  const getCellFromPoint = useGridCellPointResolver({
    gridRef,
    layout,
    renderTransaction,
  });

  const {
    fillPreview,
    onFillHandleMouseDown: handleFillHandleMouseDown,
  } = useGridAutofillDrag({
    gridRef,
    getCellFromPoint,
  });
  const {
    tableResizePreview,
    onTableResizeHandleMouseDown: handleTableResizeHandleMouseDown,
  } = useTableResizeDrag({
    gridRef,
    layout,
    renderTransaction,
  });
  const {
    onPointerDown: handlePointerDown,
  } = useGridPointerDrag({
    gridRef,
    getCellFromPoint,
    onCloseContextMenu: closeContextMenu,
  });
  const {
    tableSelectionCursor,
    isTableSelectionEvent,
    onTableSelectionPointerDown,
    onTableSelectionPointerLeave,
    onTableSelectionPointerMove,
  } = useGridTableSelection({
    gridRef,
    layout,
    renderTransaction,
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
    renderTransaction,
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
    shouldSuppressDoubleClick: isTableSelectionEvent,
    onCloseContextMenu: closeContextMenu,
    onOpenContextMenu: openContextMenu,
  });

  const rootProps = useGridRootController({
    editingCell,
    gridRef,
    keyboardClipboardHandlers: gridKeyboardClipboardHandlers,
    onScroll: handleGridScroll,
  });

  return {
    rootProps,
    viewportCanvasProps: {
      fillPreview,
      fontVersion,
      freeze,
      layout,
      renderTransaction,
      tableResizePreview,
      viewport,
      visibleWindow,
    },
    headersProps: {
      layout,
      freeze,
      renderTransaction,
      viewport,
      onColumnResizeStart: handleColumnResizeStart,
      onColumnResizeAutoFit: handleColumnResizeAutoFit,
      onColumnSelect: handleColumnHeaderSelect,
      onColumnContextMenu: handleColumnHeaderContextMenu,
      onCornerMouseDown: handleCornerHeaderMouseDown,
    },
    rowHeadersProps: {
      layout,
      freeze,
      renderTransaction,
      viewport,
      onRowResizeStart: handleRowResizeStart,
      onRowResizeAutoFit: handleRowResizeAutoFit,
      onRowSelect: handleRowHeaderSelect,
      onRowContextMenu: handleRowHeaderContextMenu,
    },
    surfaceProps: {
      cols,
      contextMenu,
      hiddenColumnsKey: activeSheetHiddenColumnsKey,
      hiddenRowsKey: activeSheetHiddenRowsKey,
      layout,
      freeze,
      renderTransaction,
      resolveMeasuredDisplay,
      rows,
      tableResizePreview,
      tableSelectionCursor,
      visibleWindow,
      onCloseContextMenu: closeContextMenu,
      onContextMenu: handleContextMenu,
      onDoubleClick: handleDoubleClick,
      onFillHandleMouseDown: handleFillHandleMouseDown,
      onPointerDown: (event: ReactPointerEvent<HTMLDivElement>) => {
        if (onTableSelectionPointerDown(event)) return;
        handlePointerDown(event);
      },
      onPointerLeave: onTableSelectionPointerLeave,
      onPointerMove: onTableSelectionPointerMove,
      onTableResizeHandleMouseDown: handleTableResizeHandleMouseDown,
    },
    resizeOverlayProps: {
      gridRef,
      resizePreview,
    },
  };
}
