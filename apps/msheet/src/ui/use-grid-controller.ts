import {
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
} from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useGridWindowController } from "./layout/use-grid-window";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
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
import type { FilterCellDisplayResolver } from "./spreadsheet-ui-session";
import { getFreezePaneMetrics } from "./freeze-pane-layout";
import { useActiveFreezePaneStoreBridge } from "./use-active-freeze-pane-store-bridge";
import {
  createGridVirtualScrollPointHost,
} from "./spreadsheet-ui-renderer";
import { useGridRendererInput } from "./use-grid-renderer-input";
import { useGridRuntime } from "./use-grid-runtime";
import { useGridSheetOverlayModel } from "./use-grid-sheet-overlay-model";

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
  const resolveFilterDisplayText = useCallback<FilterCellDisplayResolver>(
    (cell) => resolveMeasuredDisplay(cell).text,
    [resolveMeasuredDisplay],
  );
  const sheetOverlayController = useGridSheetOverlayModel({
    resolveDisplayText: resolveFilterDisplayText,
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
      scrollbarModel: gridWindow.scrollbarModel,
    }),
    [
      fontVersion,
      gridRef,
      gridRuntime,
      gridWindow.scrollbarModel,
      rendererInput,
    ],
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
    sheetOverlayController.syncFilterMenuToButtons(
      rendererRuntimeModel.sheetOverlayModel.filterHeaderButtons,
    );
  }, [
    rendererRuntimeModel.sheetOverlayModel.filterHeaderButtons,
    sheetOverlayController.syncFilterMenuToButtons,
  ]);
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
      cols,
      contextMenu,
      hiddenColumnsKey: activeSheetHiddenColumnsKey,
      hiddenRowsKey: activeSheetHiddenRowsKey,
      layout,
      gridWindow,
      host: rendererRuntimeModel.gridRootHostModel.interactionLayer,
      rows,
      sheetOverlay: {
        filterHeader: {
          ...sheetOverlayController.filterHeader,
          buttons: rendererRuntimeModel.sheetOverlayModel.filterHeaderButtons,
        },
        tableTotalRow: {
          ...sheetOverlayController.tableTotalRow,
          model: rendererRuntimeModel.sheetOverlayModel.tableTotalRowPicker,
        },
      },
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
