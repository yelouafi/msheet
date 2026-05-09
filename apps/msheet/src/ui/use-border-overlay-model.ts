import { useMemo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridViewportState } from "./layout/grid-viewport-state";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import {
  getBorderOverlayLines,
  parseBorderOverlayState,
} from "./border-overlay-model";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";

export function useBorderOverlayModel(
  layout: GridLayoutMetrics,
  viewport: Pick<GridViewportState, "scrollLeft" | "scrollTop">,
  freeze: Pick<FreezePaneMetrics, "height" | "width">,
) {
  const overlayKeys = useBorderOverlayStoreBridge();
  const overlayState = useMemo(
    () => parseBorderOverlayState(overlayKeys),
    [overlayKeys],
  );

  return useMemo(
    () => getBorderOverlayLines(overlayState, layout, viewport, freeze),
    [freeze, layout, overlayState, viewport],
  );
}
