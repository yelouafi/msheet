import { useMemo } from "react";
import { gridRenderController } from "./grid-render-controller";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";

export function useBorderOverlayModel(
  layout: GridLayoutMetrics,
  renderTransaction: GridRenderTransaction,
) {
  const overlayKeys = useBorderOverlayStoreBridge();
  const overlayState = useMemo(
    () => gridRenderController.parseBorderOverlayState(overlayKeys),
    [overlayKeys],
  );

  return useMemo(
    () => gridRenderController.createBorderOverlayCommands({
      layout,
      renderTransaction,
      state: overlayState,
    }),
    [layout, overlayState, renderTransaction],
  );
}
