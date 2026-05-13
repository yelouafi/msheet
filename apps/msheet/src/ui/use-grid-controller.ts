import {
  useCallback,
  useEffect,
  useLayoutEffect,
  useMemo,
  useRef,
  useState,
} from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useGridWindowController } from "./layout/use-grid-window";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import type { GridHeaderResizeController } from "./use-grid-header-interactions";
import { useGridResize } from "./use-grid-resize";
import { useGridRootController } from "./use-grid-root-controller";
import {
  useGridSurfaceDragModel,
  useGridSurfaceInteractionModel,
  useGridSurfacePointModel,
} from "./use-grid-surface-interaction-model";
import { useGridActiveCellStoreBridge } from "./use-grid-active-cell-store-bridge";
import { useGridActiveSheetKeysStoreBridge } from "./use-grid-active-sheet-keys-store-bridge";
import { useGridDimensionsStoreBridge } from "./use-grid-dimensions-store-bridge";
import { useGridDisplayResolverStoreBridge } from "./use-grid-display-resolver-store-bridge";
import { useGridEditorStateStoreBridge } from "./use-grid-editor-state-store-bridge";
import { useGridScrollActiveCellIntoView } from "./use-grid-scroll-active-cell-into-view";
import { getFreezePaneMetrics } from "./freeze-pane-layout";
import { useActiveFreezePaneStoreBridge } from "./use-active-freeze-pane-store-bridge";
import {
  createGridVirtualScrollPointHost,
} from "./spreadsheet-ui-renderer";
import { useGridRendererInput } from "./use-grid-renderer-input";
import { useGridRuntime } from "./use-grid-runtime";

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
  const {
    attachCanvasElement,
    runtime: gridRuntime,
  } = useGridRuntime({
    gridRef,
  });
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
    layout,
    rows,
    cols,
    viewportRuntime: gridRuntime,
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

  const pointModel = useGridSurfacePointModel({
    gridRef,
    gridWindow,
    layout,
  });
  const dragModel = useGridSurfaceDragModel({
    gridRef,
    layout,
    pointModel,
  });
  const rendererInput = useGridRendererInput({
    fillPreview: dragModel.fillPreview,
    freeze,
    gridWindow,
    layout,
    tableResizePreview: dragModel.tableResizePreview,
  });
  const rendererRuntimeModel = useMemo(
    () => gridRuntime.update({
      getGrid: () => createGridVirtualScrollPointHost(
        gridRef.current,
        rendererInput.renderTransaction.viewport,
      ),
      input: rendererInput,
      paintCacheKey: fontVersion,
      scrollbarModel: scrollbarOverlayVisible
        ? gridWindow.scrollbarModel
        : undefined,
    }),
    [
      fontVersion,
      gridRef,
      gridRuntime,
      gridWindow.scrollbarModel,
      rendererInput,
      scrollbarOverlayVisible,
    ],
  );
  useLayoutEffect(() => {
    gridRuntime.flushScheduledRepaint();
  }, [
    gridRuntime,
    rendererRuntimeModel,
  ]);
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
  const {
    rootInteractionSystem,
  } = useGridSurfaceInteractionModel({
    cols,
    dragModel,
    gridRef,
    interactionResolver:
      rendererRuntimeModel.surfaceResolverModel.interactionResolver,
    onCloseContextMenu: closeContextMenu,
    onOpenContextMenu: openContextMenu,
    pointModel,
    rendererInput,
    resizeController: headerResizeController,
    resizeDragController,
    rows,
  });
  const gridRootController = useGridRootController({
    gridRef,
    host: rendererRuntimeModel.gridRootHostModel.root,
    interactionSystem: rootInteractionSystem,
    keyboardClipboardController: gridKeyboardClipboardHandlers,
    onScrollActivity: showScrollbarOverlay,
    scrollbarActive: scrollbarOverlayVisible,
    scrollController: gridWindowController.scrollController,
    virtualScrollController: gridWindowController.virtualScrollController,
  });
  useLayoutEffect(() => {
    gridRuntime.syncRootFocus({
      isEditingCell: editingCell !== null,
    });
  }, [
    editingCell,
    gridRuntime,
  ]);
  useLayoutEffect(() => {
    gridRuntime.attachKeyboardClipboardController(
      gridRootController.keyboardClipboardController,
    );

    return () => {
      gridRuntime.attachKeyboardClipboardController(null);
    };
  }, [
    gridRootController.keyboardClipboardController,
    gridRuntime,
  ]);
  useLayoutEffect(() => {
    gridRuntime.attachRootInteractionController(
      gridRootController.interactionController,
    );

    return () => {
      gridRuntime.attachRootInteractionController(null);
    };
  }, [
    gridRootController.interactionController,
    gridRuntime,
  ]);
  useLayoutEffect(() => {
    gridRuntime.attachScrollInteractionController(
      gridRootController.scrollInteractionController,
    );

    return () => {
      gridRuntime.attachScrollInteractionController(null);
    };
  }, [
    gridRootController.scrollInteractionController,
    gridRuntime,
  ]);
  useLayoutEffect(() => {
    gridRuntime.attachSurfaceController(gridRootController.surfaceController);

    return () => {
      gridRuntime.attachSurfaceController(null);
    };
  }, [
    gridRootController.surfaceController,
    gridRuntime,
  ]);

  return {
    interactionLayerProps: {
      cols,
      contextMenu,
      hiddenColumnsKey: activeSheetHiddenColumnsKey,
      hiddenRowsKey: activeSheetHiddenRowsKey,
      layout,
      gridWindow,
      host: rendererRuntimeModel.gridRootHostModel.interactionLayer,
      resolveMeasuredDisplay,
      rows,
      onCloseContextMenu: closeContextMenu,
    },
    rootProps: gridRootController.rootProps,
    viewportCanvasProps: {
      attachCanvasElement,
      model: rendererRuntimeModel.viewportCanvasModel,
    },
    resizeOverlayProps: {
      gridRef,
      resizePreview,
    },
  };
}
