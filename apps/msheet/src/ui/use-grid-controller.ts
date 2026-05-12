import { useCallback, useEffect, useMemo, useRef, useState } from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useGridWindowController } from "./layout/use-grid-window";
import { useDocumentFontVersion } from "./use-document-font-version";
import { gridRenderController } from "./grid-render-controller";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
import { useGridInteractionControllers } from "./use-grid-interaction-controllers";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import type { GridHeaderResizeController } from "./use-grid-header-interactions";
import { useGridResize } from "./use-grid-resize";
import { useGridRootController } from "./use-grid-root-controller";
import { useGridRootInteractionSystem } from "./use-grid-root-interaction-system";
import { useTableResizeDrag } from "./use-table-resize-drag";
import type { GridSurfaceInteractionInput } from "./use-grid-surface-controller";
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

const SCROLLBAR_OVERLAY_VISIBLE_MS = 900;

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
  const [scrollbarOverlayVisible, setScrollbarOverlayVisible] = useState(false);
  const scrollbarOverlayTimeoutRef = useRef<number | null>(null);
  const showScrollbarOverlay = useCallback(() => {
    if (scrollbarOverlayTimeoutRef.current !== null) {
      window.clearTimeout(scrollbarOverlayTimeoutRef.current);
    }
    setScrollbarOverlayVisible(true);
    scrollbarOverlayTimeoutRef.current = window.setTimeout(() => {
      scrollbarOverlayTimeoutRef.current = null;
      setScrollbarOverlayVisible(false);
    }, SCROLLBAR_OVERLAY_VISIBLE_MS);
  }, []);
  useEffect(
    () => () => {
      if (scrollbarOverlayTimeoutRef.current !== null) {
        window.clearTimeout(scrollbarOverlayTimeoutRef.current);
      }
    },
    [],
  );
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
    resizeDragController,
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

  const gridWindowController = useGridWindowController({
    freeze,
    gridRef,
    layout,
    rows,
    cols,
  });
  const gridWindow = gridWindowController.model;
  useGridScrollActiveCellIntoView({
    activeCell,
    activeSheetId,
    gridRef,
    layout,
    scrollController: gridWindowController.scrollController,
    virtualScrollController: gridWindowController.virtualScrollController,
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
    gridWindow,
    gridRef,
  });

  const tableResizeDrag = useTableResizeDrag({
    getSheetPointFromPoint,
    gridRef,
    layout,
  });
  const {
    tableResizePreview,
    startTableResizeDrag,
  } = tableResizeDrag;
  const getCellFromPoint = useGridCellPointResolver({
    gridWindow,
    gridRef,
    layout,
  });

  const autofillDrag = useGridAutofillDrag({
    gridRef,
    getCellFromPoint,
  });
  const {
    fillPreview,
    startFillDrag,
  } = autofillDrag;
  const {
    frameModel,
    interactionFrameModel,
  } = useGridFrameModelsFromSections({
    cells,
    fillPreview,
    freeze,
    gridWindow,
    headers,
    layout,
    overlays,
    tables,
    tableResizePreview,
  });
  const viewportCanvasModel = useMemo(
    () => gridRenderController.createViewportCanvasModel({
      frameModel,
      paintCacheKey: fontVersion,
      scrollbarModel: scrollbarOverlayVisible
        ? gridWindow.scrollbarModel
        : undefined,
    }),
    [
      fontVersion,
      frameModel,
      gridWindow.scrollbarModel,
      scrollbarOverlayVisible,
    ],
  );
  const interactionResolver = useGridInteractionResolver({
    getSheetPointFromPoint,
    gridRef,
    interactionFrameModel,
  });
  const surfaceInteraction = useMemo<GridSurfaceInteractionInput>(
    () => ({
      cols,
      getCellFromPoint,
      interactionResolver,
      rows,
      selection,
      startFillDrag,
      startTableResizeDrag,
    }),
    [
      cols,
      getCellFromPoint,
      interactionResolver,
      rows,
      selection,
      startFillDrag,
      startTableResizeDrag,
    ],
  );
  const headerResizeController = useMemo<GridHeaderResizeController>(
    () => ({
      onColumnResizeStart: handleColumnResizeStart,
      onColumnResizeAutoFit: handleColumnResizeAutoFit,
      onRowResizeStart: handleRowResizeStart,
      onRowResizeAutoFit: handleRowResizeAutoFit,
    }),
    [
      handleColumnResizeStart,
      handleColumnResizeAutoFit,
      handleRowResizeStart,
      handleRowResizeAutoFit,
    ],
  );
  const gridInteractionControllers = useGridInteractionControllers({
    gridRef,
    surfaceInteraction,
    onCloseContextMenu: closeContextMenu,
    onOpenContextMenu: openContextMenu,
    resizeController: headerResizeController,
  });
  const gridRootInteractionSystem = useGridRootInteractionSystem({
    autofillDragController: autofillDrag,
    interactionControllers: gridInteractionControllers,
    resizeDragController,
    tableResizeDragController: tableResizeDrag,
  });
  const gridRootHostModel = useMemo(
    () => gridRenderController.createRootHostModel({
      layout,
      renderTransaction: gridWindow.renderTransaction,
      surfaceCursor: gridRootInteractionSystem.surface.surfaceCursor,
    }),
    [
      gridRootInteractionSystem.surface.surfaceCursor,
      gridWindow.renderTransaction,
      layout,
    ],
  );
  const gridRootController = useGridRootController({
    editingCell,
    gridRef,
    host: gridRootHostModel.root,
    interactionSystem: gridRootInteractionSystem,
    keyboardClipboardHandlers: gridKeyboardClipboardHandlers,
    onScrollActivity: showScrollbarOverlay,
    scrollbarActive: scrollbarOverlayVisible,
    scrollController: gridWindowController.scrollController,
    virtualScrollController: gridWindowController.virtualScrollController,
  });

  return {
    interactionLayerProps: {
      cols,
      contextMenu,
      hiddenColumnsKey: activeSheetHiddenColumnsKey,
      hiddenRowsKey: activeSheetHiddenRowsKey,
      layout,
      gridWindow,
      host: gridRootHostModel.interactionLayer,
      resolveMeasuredDisplay,
      rows,
      surfaceController: gridRootController.surfaceController,
      onCloseContextMenu: closeContextMenu,
    },
    rootProps: gridRootController.rootProps,
    viewportCanvasProps: {
      model: viewportCanvasModel,
    },
    resizeOverlayProps: {
      gridRef,
      resizePreview,
    },
  };
}
