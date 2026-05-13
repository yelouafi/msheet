import { useMemo } from "react";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import { createGridRendererCellSource } from "./grid-renderer-cell-source";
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
  const {
    displaySettings,
    reader,
    renderKey,
  } = useGridRendererCellStoreBridge();
  const headerSelection = useHeaderCanvasSelection();
  const borderOverlayKeys = useBorderOverlayStoreBridge();
  const clipboardBridge = useClipboardOverlayStoreBridge();
  const fillBridge = useFillHandleOverlayStoreBridge();
  const refHighlightBridge = useRefHighlightOverlayStoreBridge();
  const tableModel = useGridTableModelStoreBridge();
  const clipboard = useMemo(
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
  const fill = useMemo(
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
  const referenceHighlights = useMemo(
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
  const cells = useMemo(
    () => ({
      displaySettings,
      reader,
      renderKey,
    }),
    [
      displaySettings,
      reader,
      renderKey,
    ],
  );
  const overlays = useMemo(
    () => ({
      borderOverlayKeys,
      clipboard,
      fill,
      referenceHighlights,
    }),
    [
      borderOverlayKeys,
      clipboard,
      fill,
      referenceHighlights,
    ],
  );
  const cellSource = useMemo(
    () => createGridRendererCellSource(layout, cells),
    [
      cells.displaySettings,
      cells.reader,
      cells.renderKey,
      layout,
    ],
  );

  return useMemo(
    () => ({
      cells: {
        cellSource,
      },
      fillPreview,
      freeze,
      headers: headerSelection,
      layout,
      overlays,
      renderTransaction: gridWindow.renderTransaction,
      tables: tableModel,
      tableResizePreview,
      visibleWindow: gridWindow.visibleWindow,
    }),
    [
      cellSource,
      fillPreview,
      freeze,
      gridWindow.renderTransaction,
      gridWindow.visibleWindow,
      headerSelection,
      layout,
      overlays,
      tableModel,
      tableResizePreview,
    ],
  );
}
