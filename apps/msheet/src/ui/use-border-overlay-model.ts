import { useMemo } from "react";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
import {
  getBorderOverlayLines,
  parseBorderOverlayState,
} from "./border-overlay-model";
import { useBorderOverlayStoreBridge } from "./use-border-overlay-store-bridge";

export function useBorderOverlayModel(
  layout: GridLayoutMetrics,
  renderTransaction: GridRenderTransaction,
) {
  const overlayKeys = useBorderOverlayStoreBridge();
  const overlayState = useMemo(
    () => parseBorderOverlayState(overlayKeys),
    [overlayKeys],
  );

  return useMemo(
    () => getBorderOverlayLines(overlayState, layout, renderTransaction),
    [layout, overlayState, renderTransaction],
  );
}
