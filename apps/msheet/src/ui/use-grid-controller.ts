import {
  useLayoutEffect,
  useMemo,
  useRef,
} from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useGridWindowController } from "./layout/use-grid-window";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import type { GridHeaderResizeController } from "./use-grid-header-interactions";
import { useGridResize } from "./use-grid-resize";
import {
  useGridSurfaceDragModel,
  useGridSurfaceInteractionModel,
  useGridSurfacePointModel,
} from "./use-grid-surface-interaction-model";
import {
  getGridRootElementProps,
} from "./grid-dom-bridge";
import { useGridActiveCellStoreBridge } from "./use-grid-active-cell-store-bridge";
import { useGridActiveSheetKeysStoreBridge } from "./use-grid-active-sheet-keys-store-bridge";
import { useGridDimensionsStoreBridge } from "./use-grid-dimensions-store-bridge";
import { useGridDisplayResolverStoreBridge } from "./use-grid-display-resolver-store-bridge";
import { useGridEditorStateStoreBridge } from "./use-grid-editor-state-store-bridge";
import { gridRendererSession } from "../store/grid-renderer-session";
import {
  createGridVirtualScrollPointHost,
} from "./spreadsheet-ui-renderer";
import { useGridRendererInput } from "./use-grid-renderer-input";
import {
  useGridRuntime,
  useGridRuntimeContextMenuState,
  useGridRuntimeSheetOverlayModel,
} from "./use-grid-runtime";
import { useGridSheetOverlayModel } from "./use-grid-sheet-overlay-model";
import type { GridContextMenuKind } from "./grid-context-menu-types";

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
  const contextMenu = useGridRuntimeContextMenuState<GridContextMenuKind>(
    gridRuntime,
  );
  const {
    closeContextMenu,
    openContextMenu,
  } = gridRuntime;
  const layout = useActiveSheetLayoutMetrics();
  const fontVersion = useDocumentFontVersion();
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
    layout,
    rows,
    cols,
    session: gridRendererSession,
    viewportRuntime: gridRuntime,
  });
  const gridWindow = gridWindowController.model;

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
      contextMenu: {
        session: gridRendererSession,
      },
      input: rendererInput,
      paintCacheKey: fontVersion,
      scrollbarModel: gridWindow.scrollbarModel,
    }),
    [
      fontVersion,
      gridRef,
      gridRuntime,
      gridWindow.scrollbarModel,
      contextMenu?.kind,
      rendererInput,
    ],
  );
  const sheetOverlayModel = useGridRuntimeSheetOverlayModel(
    gridRuntime,
    rendererRuntimeModel.sheetOverlayModel,
  );
  const sheetOverlay = useGridSheetOverlayModel(sheetOverlayModel);
  const rootProps = useMemo(
    () =>
      getGridRootElementProps({
        gridRef,
        host: rendererRuntimeModel.gridRootHostModel.root,
      }),
    [
      gridRef,
      rendererRuntimeModel.gridRootHostModel.root,
    ],
  );
  useLayoutEffect(() => {
    gridRuntime.syncActiveCellIntoView({
      activeCell,
    });
  }, [
    activeCell.col,
    activeCell.row,
    activeSheetId,
    gridRuntime,
    layout,
  ]);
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
  useLayoutEffect(() => {
    gridRuntime.syncHostState({
      isEditingCell: editingCell !== null,
      interactionSystem: rootInteractionSystem,
      keyboardClipboardController: gridKeyboardClipboardHandlers,
    });
  }, [
    editingCell,
    gridKeyboardClipboardHandlers,
    gridRuntime,
    rootInteractionSystem,
  ]);

  return {
    interactionLayerProps: {
      contextMenu: contextMenu && rendererRuntimeModel.contextMenuModel
        ? {
            model: rendererRuntimeModel.contextMenuModel,
            state: contextMenu,
          }
        : null,
      layout,
      gridWindow,
      host: rendererRuntimeModel.gridRootHostModel.interactionLayer,
      sheetOverlay,
      onCloseContextMenu: closeContextMenu,
    },
    rootProps,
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
