import type { CSSProperties } from "react";
import { gridRenderController } from "./grid-render-controller";
import type { LayoutRect } from "./spreadsheet-ui-layout";
import type { GridRenderTransaction, OverlayPanePlacement } from "./spreadsheet-ui-renderer";

export function getInteractionLayerOverlayRectStyle({
  placement,
  rect,
  renderTransaction,
}: {
  placement: OverlayPanePlacement;
  rect: LayoutRect;
  renderTransaction: GridRenderTransaction;
}): Pick<CSSProperties, "left" | "top"> {
  const viewportRect = gridRenderController.getGridOverlayViewportRect(renderTransaction, {
    ...placement,
    rect,
  });
  if (!viewportRect) {
    return {
      left: `${rect.left}px`,
      top: `${rect.top}px`,
    };
  }

  return {
    left: `${viewportRect.left - renderTransaction.sheetSurfaceRect.left}px`,
    top: `${viewportRect.top - renderTransaction.sheetSurfaceRect.top}px`,
  };
}
