import { useMemo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  getBorderOverlayLines,
  parseBorderOverlayState,
} from "./border-overlay-model";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";

export function useBorderOverlayModel(layout: GridLayoutMetrics) {
  const overlayKeys = useBorderOverlayStoreBridge();
  const overlayState = useMemo(
    () => parseBorderOverlayState(overlayKeys),
    [overlayKeys],
  );

  return useMemo(
    () => getBorderOverlayLines(overlayState, layout),
    [layout, overlayState],
  );
}
