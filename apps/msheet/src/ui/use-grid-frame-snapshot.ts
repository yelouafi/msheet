import { useMemo } from "react";
import type { TableResizePreview } from "@msheet/renderer";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import type {
  GridLayoutMetrics,
  GridWindow,
} from "./spreadsheet-ui-layout";
import type { AutofillPlan } from "./spreadsheet-ui-session";
import {
  createGridFrameSnapshot,
  type GridFrameSnapshot,
  type GridFrameSourceSnapshot,
} from "./grid-frame-snapshot";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";
import { useSheetCanvasStoreBridge } from "./use-sheet-canvas-store-bridge";
import { useTableResizeOverlayStoreBridge } from "./use-table-resize-overlay-store-bridge";

interface GridFrameSnapshotInput {
  fillPreview: AutofillPlan | null;
  freeze: FreezePaneMetrics;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  tableResizePreview: TableResizePreview | null;
  visibleWindow: GridWindow;
}

export function useGridFrameSnapshot({
  fillPreview,
  freeze,
  layout,
  renderTransaction,
  tableResizePreview,
  visibleWindow,
}: GridFrameSnapshotInput): GridFrameSnapshot {
  const source = useGridFrameSourceSnapshot();

  return useMemo(
    () => createGridFrameSnapshot({
      fillPreview,
      freeze,
      layout,
      renderTransaction,
      source,
      tableResizePreview,
      visibleWindow,
    }),
    [
      fillPreview,
      freeze,
      layout,
      renderTransaction,
      source,
      tableResizePreview,
      visibleWindow,
    ],
  );
}

export function useGridFrameSourceSnapshot(): GridFrameSourceSnapshot {
  const {
    activeCell,
    cellReader,
    displaySettings,
    renderKey,
    tables,
  } = useSheetCanvasStoreBridge();
  const headerSelection = useHeaderCanvasSelection();
  const borderOverlayKeys = useBorderOverlayStoreBridge();
  const clipboardBridge = useClipboardOverlayStoreBridge();
  const fillBridge = useFillHandleOverlayStoreBridge();
  const refHighlightBridge = useRefHighlightOverlayStoreBridge();
  const tableResizeBridge = useTableResizeOverlayStoreBridge();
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
  const tableResizeModel = useMemo(
    () => ({
      activeCell: tableResizeBridge.activeCell,
      activeSheetId: tableResizeBridge.activeSheetId,
      editingCell: tableResizeBridge.editingCell,
      tables: tableResizeBridge.tables,
    }),
    [
      tableResizeBridge.activeCell,
      tableResizeBridge.activeSheetId,
      tableResizeBridge.editingCell,
      tableResizeBridge.tables,
    ],
  );

  return useMemo(
    () => ({
      activeCell,
      borderOverlayKeys,
      cellReader,
      clipboardModel,
      displaySettings,
      fillModel,
      headerSelection,
      refHighlightModel,
      renderKey,
      tableResizeModel,
      tables,
    }),
    [
      activeCell,
      borderOverlayKeys,
      cellReader,
      clipboardModel,
      displaySettings,
      fillModel,
      headerSelection,
      refHighlightModel,
      renderKey,
      tableResizeModel,
      tables,
    ],
  );
}
