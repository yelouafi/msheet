import { useMemo } from "react";
import type { GridFrameSource } from "./grid-frame-source";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";
import { useClipboardOverlayStoreBridge } from "./use-clipboard-overlay-store-bridge";
import { useFillHandleOverlayStoreBridge } from "./use-fill-handle-overlay-store-bridge";
import { useGridTableModelStoreBridge } from "./use-grid-table-model-store-bridge";
import { useHeaderCanvasSelection } from "./use-header-canvas-store-bridge";
import { useRefHighlightOverlayStoreBridge } from "./use-ref-highlight-overlay-store-bridge";
import { useGridFrameCellStoreBridge } from "./use-grid-frame-cell-store-bridge";

export function useGridFrameSource(): GridFrameSource {
  const {
    displaySettings,
    reader,
    renderKey,
  } = useGridFrameCellStoreBridge();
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
      borderKeys: borderOverlayKeys,
      clipboard: clipboardModel,
      fill: fillModel,
      referenceHighlights: refHighlightModel,
    }),
    [
      borderOverlayKeys,
      clipboardModel,
      fillModel,
      refHighlightModel,
    ],
  );
  const headers = useMemo(
    () => ({
      selection: headerSelection,
    }),
    [headerSelection],
  );
  const tables = useMemo(
    () => ({
      model: tableModel,
    }),
    [tableModel],
  );

  return useMemo(
    () => ({
      cells,
      headers,
      overlays,
      tables,
    }),
    [
      cells,
      headers,
      overlays,
      tables,
    ],
  );
}
