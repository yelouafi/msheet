import { useLayoutEffect, type RefObject } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { FreezePaneMetrics } from "./freeze-pane-layout";
import type { GridRootScrollController } from "./use-grid-root-interaction-system";

interface UseGridScrollActiveCellIntoViewOptions {
  activeCell: CellCoord;
  activeSheetId: string;
  freeze: Pick<FreezePaneMetrics, "height" | "width">;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  scrollController: GridRootScrollController;
}

export function useGridScrollActiveCellIntoView({
  activeCell,
  activeSheetId,
  freeze,
  gridRef,
  layout,
  scrollController,
}: UseGridScrollActiveCellIntoViewOptions): void {
  useLayoutEffect(() => {
    const grid = gridRef.current;
    if (!grid) return;

    const left = layout.columnBoundaries[activeCell.col];
    const right = layout.columnBoundaries[activeCell.col + 1];
    const top = layout.rowBoundaries[activeCell.row];
    const bottom = layout.rowBoundaries[activeCell.row + 1];
    if (
      left === undefined ||
      right === undefined ||
      top === undefined ||
      bottom === undefined
    ) {
      return;
    }

    const rect = grid.getBoundingClientRect();
    const visibleWidth = Math.max(0, (grid.clientWidth || rect.width) - ROW_HEADER_WIDTH - freeze.width);
    const visibleHeight = Math.max(0, (grid.clientHeight || rect.height) - COL_HEADER_HEIGHT - freeze.height);
    let nextLeft = grid.scrollLeft;
    let nextTop = grid.scrollTop;

    if (left >= freeze.width) {
      const relativeLeft = left - freeze.width;
      const relativeRight = right - freeze.width;
      if (relativeLeft < nextLeft) {
        nextLeft = relativeLeft;
      } else if (relativeRight > nextLeft + visibleWidth) {
        nextLeft = relativeRight - visibleWidth;
      }
    }

    if (top >= freeze.height) {
      const relativeTop = top - freeze.height;
      const relativeBottom = bottom - freeze.height;
      if (relativeTop < nextTop) {
        nextTop = relativeTop;
      } else if (relativeBottom > nextTop + visibleHeight) {
        nextTop = relativeBottom - visibleHeight;
      }
    }

    nextLeft = Math.max(0, nextLeft);
    nextTop = Math.max(0, nextTop);

    if (nextLeft === grid.scrollLeft && nextTop === grid.scrollTop) return;
    grid.scrollLeft = nextLeft;
    grid.scrollTop = nextTop;
    scrollController.onScroll({
      scrollLeft: nextLeft,
      scrollTop: nextTop,
    });
  }, [
    activeCell.col,
    activeCell.row,
    activeSheetId,
    freeze.height,
    freeze.width,
    gridRef,
    layout,
    scrollController,
  ]);
}
