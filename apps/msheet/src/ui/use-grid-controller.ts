import { useMemo, useRef } from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useGridWindow } from "./layout/use-grid-window";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useGridBodyOverlayInteractions } from "./use-grid-body-overlay-interactions";
import { useGridBodyInteractions } from "./use-grid-body-interactions";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
import { useGridHeaderInteractions } from "./use-grid-header-interactions";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import { useGridPointerDrag } from "./use-grid-pointer-drag";
import { useGridResize } from "./use-grid-resize";
import { useGridRootController } from "./use-grid-root-controller";
import { useTableResizeDrag } from "./use-table-resize-drag";
import { useGridTableSelection } from "./use-grid-table-selection";
import { resolveGridSurfaceCursor } from "./grid-surface-cursor";
import { createGridSurfacePointerDownDispatcher } from "./grid-surface-pointer-dispatcher";
import { createGridSurfacePointerHoverDispatcher } from "./grid-surface-pointer-hover-dispatcher";
import { useGridActiveCellStoreBridge } from "./use-grid-active-cell-store-bridge";
import { useGridActiveSheetKeysStoreBridge } from "./use-grid-active-sheet-keys-store-bridge";
import { useGridDimensionsStoreBridge } from "./use-grid-dimensions-store-bridge";
import { useGridDisplayResolverStoreBridge } from "./use-grid-display-resolver-store-bridge";
import { useGridEditorStateStoreBridge } from "./use-grid-editor-state-store-bridge";
import { useGridScrollActiveCellIntoView } from "./use-grid-scroll-active-cell-into-view";
import { getFreezePaneMetrics } from "./freeze-pane-layout";
import { useActiveFreezePaneStoreBridge } from "./use-active-freeze-pane-store-bridge";
import {
  useGridFrameModelsFromSections,
} from "./use-grid-frame-models";
import { useGridFrameSource } from "./use-grid-frame-source";
import {
  useGridCellPointResolver,
  useGridInteractionResolver,
  useGridSheetPointResolver,
} from "./use-grid-interaction-resolver";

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

  const frameSource = useGridFrameSource();
  const {
    cells,
    headers,
    overlays,
    tables,
  } = frameSource;
  const selection = overlays.fillModel.selection;
  const getSheetPointFromPoint = useGridSheetPointResolver({
    gridRef,
    renderTransaction,
  });

  const {
    tableResizePreview,
    startTableResizeDrag,
  } = useTableResizeDrag({
    getSheetPointFromPoint,
    gridRef,
    layout,
  });
  const getCellFromPoint = useGridCellPointResolver({
    gridRef,
    layout,
    renderTransaction,
  });

  const {
    fillPreview,
    startFillDrag,
  } = useGridAutofillDrag({
    gridRef,
    getCellFromPoint,
  });
  const {
    frameModel,
    interactionFrameModel,
  } = useGridFrameModelsFromSections({
    cells,
    fillPreview,
    freeze,
    headers,
    layout,
    overlays,
    renderTransaction,
    tables,
    tableResizePreview,
    visibleWindow,
  });
  const interactionResolver = useGridInteractionResolver({
    getSheetPointFromPoint,
    gridRef,
    interactionFrameModel,
  });
  const {
    bodyOverlayCursor,
    onBodyOverlayPointerDown,
    onBodyOverlayPointerLeave,
    onBodyOverlayPointerMove,
  } = useGridBodyOverlayInteractions({
    interactionResolver,
    startFillDrag,
    startTableResizeDrag,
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
    interactionResolver,
    selection,
  });
  const {
    rootHeaderHandlers,
  } = useGridHeaderInteractions({
    gridRef,
    interactionResolver,
    rows,
    cols,
    onOpenContextMenu: openContextMenu,
    onColumnResizeStart: handleColumnResizeStart,
    onColumnResizeAutoFit: handleColumnResizeAutoFit,
    onRowResizeStart: handleRowResizeStart,
    onRowResizeAutoFit: handleRowResizeAutoFit,
  });
  const {
    onDoubleClick: handleDoubleClick,
    onContextMenu: handleContextMenu,
  } = useGridBodyInteractions({
    gridRef,
    rows,
    cols,
    getCellFromPoint,
    selection,
    shouldSuppressDoubleClick: isTableSelectionEvent,
    onCloseContextMenu: closeContextMenu,
    onOpenContextMenu: openContextMenu,
  });
  const onSurfacePointerDown = useMemo(
    () => createGridSurfacePointerDownDispatcher({
      onBodyOverlayPointerDown,
      onCellPointerDown: handlePointerDown,
      onTableSelectionPointerDown,
    }),
    [
      handlePointerDown,
      onBodyOverlayPointerDown,
      onTableSelectionPointerDown,
    ],
  );
  const {
    onPointerLeave: onSurfacePointerLeave,
    onPointerMove: onSurfacePointerMove,
  } = useMemo(
    () => createGridSurfacePointerHoverDispatcher({
      onBodyOverlayPointerLeave,
      onBodyOverlayPointerMove,
      onTableSelectionPointerLeave,
      onTableSelectionPointerMove,
    }),
    [
      onBodyOverlayPointerLeave,
      onBodyOverlayPointerMove,
      onTableSelectionPointerLeave,
      onTableSelectionPointerMove,
    ],
  );
  const surfaceCursor = resolveGridSurfaceCursor({
    bodyOverlayCursor,
    tableSelectionCursor,
  });
  const rootProps = useGridRootController({
    editingCell,
    gridRef,
    keyboardClipboardHandlers: gridKeyboardClipboardHandlers,
    mouseHandlers: rootHeaderHandlers,
    onScroll: handleGridScroll,
  });

  return {
    rootProps,
    viewportCanvasProps: {
      frameModel,
      fontVersion,
      viewport,
    },
    scrollSizerProps: {
      layout,
      freeze,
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
      surfaceCursor,
      visibleWindow,
      onCloseContextMenu: closeContextMenu,
      onContextMenu: handleContextMenu,
      onDoubleClick: handleDoubleClick,
      onPointerDown: onSurfacePointerDown,
      onPointerLeave: onSurfacePointerLeave,
      onPointerMove: onSurfacePointerMove,
    },
    resizeOverlayProps: {
      gridRef,
      resizePreview,
    },
  };
}
