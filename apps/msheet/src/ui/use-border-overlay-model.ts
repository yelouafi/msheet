import { useMemo } from "react";
import { gridRenderController } from "./grid-render-controller";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridWindowModel } from "./spreadsheet-ui-renderer";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";

export function useBorderOverlayModel(
  layout: GridLayoutMetrics,
  gridWindow: GridWindowModel,
) {
  const overlayKeys = useBorderOverlayStoreBridge();
  const overlayState = useMemo(
    () => gridRenderController.parseBorderOverlayState(overlayKeys),
    [overlayKeys],
  );
  const { renderTransaction } = gridWindow;

  return useMemo(
    () => gridRenderController.createBorderOverlayCommands({
      layout,
      renderTransaction,
      state: overlayState,
    }),
    [layout, overlayState, renderTransaction],
  );
}
