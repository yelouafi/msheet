import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { createGridRendererSnapshot } from "./grid-renderer-snapshot-builder";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellReadContext, CellReadModel } from "./spreadsheet-ui-session";
import type {
  GridFrameFillPreview,
  GridRendererSnapshot,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useGridRendererCellStoreBridge } from "./use-grid-renderer-cell-store-bridge";
import { useGridTableModelStoreBridge } from "./use-grid-table-model-store-bridge";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";

interface UseGridRendererSnapshotInput {
  fillPreview: GridFrameFillPreview | null;
  freeze: FreezePaneMetrics;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
  tableResizePreview: TableResizePreview | null;
}

export function useGridRendererSnapshot({
  fillPreview,
  freeze,
  gridWindow,
  layout,
  tableResizePreview,
}: UseGridRendererSnapshotInput): GridRendererSnapshot<CellReadModel, CellReadContext> {
  const cells = useGridRendererCellStoreBridge();
  const headerSelection = useHeaderCanvasSelection();
  const borderOverlayKeys = useBorderOverlayStoreBridge();
  const clipboardBridge = useClipboardOverlayStoreBridge();
  const fillBridge = useFillHandleOverlayStoreBridge();
  const refHighlightBridge = useRefHighlightOverlayStoreBridge();
  const tableModel = useGridTableModelStoreBridge();

  return useMemo(
    () => createGridRendererSnapshot({
      borderOverlayKeys,
      cells,
      clipboard: clipboardBridge,
      fill: fillBridge,
      fillPreview,
      freeze,
      gridWindow,
      headers: headerSelection,
      layout,
      referenceHighlights: refHighlightBridge,
      tables: tableModel,
      tableResizePreview,
    }),
    [
      borderOverlayKeys,
      cells,
      clipboardBridge.activeSheetId,
      clipboardBridge.clipboard,
      clipboardBridge.clipboardMode,
      clipboardBridge.showClipboardOverlay,
      fillBridge.editingCell,
      fillBridge.selection,
      fillBridge.spillAnchor,
      fillPreview,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      headerSelection,
      layout,
      refHighlightBridge.activeSheetName,
      refHighlightBridge.editingSheetName,
      refHighlightBridge.formulaRefs,
      tableModel,
      tableResizePreview,
    ],
  );
}
