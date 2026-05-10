import { useMemo } from "react";
import {
  createBorderOverlayCommands,
  parseBorderOverlayState,
} from "@msheet/renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction } from "./spreadsheet-ui-renderer";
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
    () => createBorderOverlayCommands({
      layout,
      renderTransaction,
      state: overlayState,
    }),
    [layout, overlayState, renderTransaction],
  );
}
