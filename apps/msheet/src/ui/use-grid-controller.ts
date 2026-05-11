import { useMemo, useRef } from "react";
import { useActiveSheetLayoutMetrics } from "./layout/use-active-sheet-layout-metrics";
import { useGridWindow } from "./layout/use-grid-window";
import { useDocumentFontVersion } from "./use-document-font-version";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import { useGridContextMenuController } from "./use-grid-context-menu-controller";
import {
  useGridHeaderInteractions,
  type GridHeaderController,
} from "./use-grid-header-interactions";
import { useGridKeyboardClipboardHandlers } from "./use-grid-keyboard-clipboard-handlers";
import { useGridResize } from "./use-grid-resize";
import { useGridRootController } from "./use-grid-root-controller";
import { useTableResizeDrag } from "./use-table-resize-drag";
import type { GridSurfaceInteractionInput } from "./grid-surface-interaction-input";
import {
  useGridSurfaceController,
  type GridSurfaceController,
} from "./use-grid-surface-controller";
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

interface GridInteractionControllers {
  header: GridHeaderController;
  surface: GridSurfaceController;
}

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
  const headerController = useGridHeaderInteractions({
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
  const surfaceController = useGridSurfaceController({
    gridRef,
    interaction: surfaceInteraction,
    onCloseContextMenu: closeContextMenu,
    onOpenContextMenu: openContextMenu,
  });
  const gridInteractionControllers = useMemo<GridInteractionControllers>(
    () => ({
      header: headerController,
      surface: surfaceController,
    }),
    [
      headerController,
      surfaceController,
    ],
  );
  const rootProps = useGridRootController({
    editingCell,
    gridRef,
    headerController: gridInteractionControllers.header,
    keyboardClipboardHandlers: gridKeyboardClipboardHandlers,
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
      surfaceController: gridInteractionControllers.surface,
      visibleWindow,
      onCloseContextMenu: closeContextMenu,
    },
    resizeOverlayProps: {
      gridRef,
      resizePreview,
    },
  };
}
