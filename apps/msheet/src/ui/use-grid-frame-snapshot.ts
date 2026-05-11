import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { gridRenderController } from "./grid-render-controller";
import type {
  GridInteractionFrameModel,
  GridFrameSnapshotSource as RendererGridFrameSnapshotSource,
  GridRenderTransaction,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { AutofillPlan, CellReadModel } from "./spreadsheet-ui-session";
import {
  type GridFrameSnapshot,
  type GridFrameSourceSnapshot,
} from "./grid-frame-snapshot";
import { createSheetCanvasCellSourceProvider } from "./sheet-canvas-cell-model";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";
import { useSheetCanvasStoreBridge } from "./use-sheet-canvas-store-bridge";
import { useGridTableModelStoreBridge } from "./use-grid-table-model-store-bridge";

interface GridFrameSnapshotInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

interface GridInteractionFrameSnapshotInput {
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
  tableResizePreview: TableResizePreview | null;
}

export function useGridFrameSnapshot({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
  visibleWindow,
}: GridFrameSnapshotInput): GridFrameSnapshot {
  return useMemo(
    () => {
      const cellSourceProvider = createSheetCanvasCellSourceProvider(
        layout,
        source.displaySettings,
        source.cellReader,
      );
      const rendererSource: RendererGridFrameSnapshotSource<CellReadModel> = {
        borderOverlayKeys: source.borderOverlayKeys,
        cellSourceProvider,
        clipboardModel: source.clipboardModel,
        fillModel: source.fillModel,
        headerSelection: source.headerSelection,
        refHighlightModel: source.refHighlightModel,
        tableModel: source.tableModel,
      };

      return gridRenderController.createFrameSnapshot({
        freeze,
        layout,
        previewBounds: fillPreview?.expanded ?? null,
        renderTransaction,
        source: rendererSource,
        tableResizePreview,
        visibleWindow,
      });
    },
    [
      fillPreview,
      freeze,
      layout,
      renderTransaction,
      source.borderOverlayKeys,
      source.cellReader,
      source.clipboardModel,
      source.displaySettings,
      source.fillModel,
      source.headerSelection,
      source.refHighlightModel,
      source.tableModel,
      tableResizePreview,
      visibleWindow,
    ],
  );
}

export function useGridInteractionFrameSnapshot({
  layout,
  renderTransaction,
  source,
  tableResizePreview,
}: GridInteractionFrameSnapshotInput): GridInteractionFrameModel {
  return useMemo(
    () => gridRenderController.createInteractionFrame({
      fillModel: source.fillModel,
      layout,
      renderTransaction,
      tableModel: source.tableModel,
      tableResizePreview,
    }),
    [
      layout,
      renderTransaction,
      source.fillModel,
      source.tableModel,
      tableResizePreview,
    ],
  );
}

export function useGridFrameSourceSnapshot(): GridFrameSourceSnapshot {
  const {
    cellReader,
    displaySettings,
    renderKey,
  } = useSheetCanvasStoreBridge();
  const headerSelection = useHeaderCanvasSelection();
  const borderOverlayKeys = useBorderOverlayStoreBridge();
  const clipboardBridge = useClipboardOverlayStoreBridge();
  const fillBridge = useFillHandleOverlayStoreBridge();
  const refHighlightBridge = useRefHighlightOverlayStoreBridge();
  const tableModel = useGridTableModelStoreBridge();
  const clipboardModel = useMemo(
    () => ({
      activeSheetId: clipboardBridge.activeSheetId,
      clipboard: clipboardBridge.clipboard
        ? {
            bounds: clipboardBridge.clipboard.bounds,
            sourceSheetId: clipboardBridge.clipboard.sourceSheetId,
          }
        : null,
      clipboardMode: clipboardBridge.clipboardMode,
      showClipboardOverlay: clipboardBridge.showClipboardOverlay,
    }),
    [
      clipboardBridge.activeSheetId,
      clipboardBridge.clipboard,
      clipboardBridge.clipboardMode,
      clipboardBridge.showClipboardOverlay,
    ],
  );
  const fillModel = useMemo(
    () => ({
      editingCell: fillBridge.editingCell,
      selection: fillBridge.selection,
      spillAnchor: fillBridge.spillAnchor,
    }),
    [
      fillBridge.editingCell,
      fillBridge.selection,
      fillBridge.spillAnchor,
    ],
  );
  const refHighlightModel = useMemo(
    () => ({
      activeSheetName: refHighlightBridge.activeSheetName,
      editingSheetName: refHighlightBridge.editingSheetName,
      formulaRefs: refHighlightBridge.formulaRefs,
    }),
    [
      refHighlightBridge.activeSheetName,
      refHighlightBridge.editingSheetName,
      refHighlightBridge.formulaRefs,
    ],
  );

  return useMemo(
    () => ({
      borderOverlayKeys,
      cellReader,
      clipboardModel,
      displaySettings,
      fillModel,
      headerSelection,
      refHighlightModel,
      renderKey,
      tableModel,
    }),
    [
      borderOverlayKeys,
      cellReader,
      clipboardModel,
      displaySettings,
      fillModel,
      headerSelection,
      refHighlightModel,
      renderKey,
      tableModel,
    ],
  );
}
