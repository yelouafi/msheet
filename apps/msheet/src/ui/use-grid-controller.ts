import {
  useLayoutEffect,
  useMemo,
  useReducer,
  useRef,
} from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import type { GridHeaderResizeController } from "./use-grid-header-interactions";
import { useGridResize } from "./use-grid-resize";
import {
  useGridSurfaceDragModel,
  useGridSurfaceInteractionModel,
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
import { useSpreadsheetStore } from "../store/spreadsheet-store";
import {
  useGridRuntime,
  useGridRuntimeContextMenuState,
  useGridRuntimeSheetOverlayModel,
} from "./use-grid-runtime";
import type { GridContextMenuKind } from "./grid-context-menu-types";
import type {
  CellReadContext,
  CellReadModel,
  FilterHeaderMenuModel,
  GridContextMenuModel,
  WorksheetFilterSort,
  WorksheetFilterTarget,
} from "./spreadsheet-ui-session";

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
  const rendererStoreState = useSpreadsheetStore();
  const [viewportRevision, markViewportChanged] = useReducer(
    (revision: number) => revision + 1,
    0,
  );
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
  const rendererRuntimeModel = useMemo(
    () => gridRuntime.updateFromSession<
      CellReadModel,
      CellReadContext,
      WorksheetFilterTarget,
      WorksheetFilterSort,
      FilterHeaderMenuModel,
      GridContextMenuKind,
      GridContextMenuModel
    >({
      cols,
      contextMenu: {
        session: gridRendererSession,
      },
      layout,
      onViewportChange: markViewportChanged,
      paintCacheKey: fontVersion,
      rows,
      session: gridRendererSession,
    }),
    [
      cols,
      fontVersion,
      gridRef,
      gridRuntime,
      contextMenu?.kind,
      contextMenu?.x,
      contextMenu?.y,
      layout,
      rendererStoreState,
      rows,
      viewportRevision,
    ],
  );
  const gridWindow = rendererRuntimeModel.gridWindow;
  const pointModel = rendererRuntimeModel.surfaceResolverModel;
  const { freeze } = gridWindow.renderTransaction;
  useLayoutEffect(() => {
    gridRuntime.syncWindowHostState({
      attached: true,
    });

    return () => {
      gridRuntime.syncWindowHostState({
        attached: false,
      });
    };
  }, [
    freeze.frozenColumns,
    freeze.frozenRows,
    freeze.height,
    freeze.width,
    gridRuntime,
    layout,
  ]);
  const dragModel = useGridSurfaceDragModel({
    gridRef,
    layout,
    pointModel,
    setFillPreview: gridRuntime.setFillPreview,
    setTableResizePreview: gridRuntime.setTableResizePreview,
  });
  const sheetOverlayModel = useGridRuntimeSheetOverlayModel(
    gridRuntime,
    rendererRuntimeModel.sheetOverlayModel,
  );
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
    resizeController: headerResizeController,
    resizeDragController,
    rows,
    selection: rendererRuntimeModel.interactionFrameModel.fillModel.selection,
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
      contextMenu: rendererRuntimeModel.contextMenu,
      layout,
      gridWindow,
      host: rendererRuntimeModel.gridRootHostModel.interactionLayer,
      sheetOverlayModel,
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
