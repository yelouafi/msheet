import type { LayoutRect } from "@msheet/grid-layout";
import type { GridOverlayHitTarget } from "./grid-hit-testing";
import type { GridRenderTransaction } from "./transaction";

export function getSheetOverlayHostLocalRect(
  renderTransaction: GridRenderTransaction,
  target: GridOverlayHitTarget,
): LayoutRect | null {
  const stickyX = target.stickyX === true;
  const stickyY = target.stickyY === true;
  const pane = renderTransaction.splitPane?.enabled
    ? renderTransaction.cellPanes.find((candidate) => (
        candidate.splitPaneId === renderTransaction.splitPane?.activePaneId
      ))
    : renderTransaction.cellPanes.find((candidate) =>
        candidate.frozenColumns === stickyX && candidate.frozenRows === stickyY
      );
  if (!pane) return null;

  const paneHostLeft = Math.max(
    0,
    pane.viewportRect.left - renderTransaction.sheetSurfaceRect.left,
  );
  const paneHostTop = Math.max(
    0,
    pane.viewportRect.top - renderTransaction.sheetSurfaceRect.top,
  );
  const stickyLeftOffset = stickyX ? target.stickyLeftOffset ?? 0 : 0;
  const stickyTopOffset = stickyY ? target.stickyTopOffset ?? 0 : 0;

  return {
    ...target.rect,
    left: paneHostLeft + target.rect.left - pane.sheetViewport.left -
      stickyLeftOffset,
    top: paneHostTop + target.rect.top - pane.sheetViewport.top -
      stickyTopOffset,
  };
}
