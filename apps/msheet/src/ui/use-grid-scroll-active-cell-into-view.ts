import { useLayoutEffect, type RefObject } from "react";
import { COL_HEADER_HEIGHT, ROW_HEADER_WIDTH } from "./layout/grid-constants";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

interface UseGridScrollActiveCellIntoViewOptions {
  activeCell: CellCoord;
  activeSheetId: string;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  measureViewport: () => void;
}

export function useGridScrollActiveCellIntoView({
  activeCell,
  activeSheetId,
  gridRef,
  layout,
  measureViewport,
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
    const visibleWidth = Math.max(0, (grid.clientWidth || rect.width) - ROW_HEADER_WIDTH);
    const visibleHeight = Math.max(0, (grid.clientHeight || rect.height) - COL_HEADER_HEIGHT);
    let nextLeft = grid.scrollLeft;
    let nextTop = grid.scrollTop;

    if (left < nextLeft) {
      nextLeft = left;
    } else if (right > nextLeft + visibleWidth) {
      nextLeft = right - visibleWidth;
    }

    if (top < nextTop) {
      nextTop = top;
    } else if (bottom > nextTop + visibleHeight) {
      nextTop = bottom - visibleHeight;
    }

    nextLeft = Math.max(0, nextLeft);
    nextTop = Math.max(0, nextTop);

    if (nextLeft === grid.scrollLeft && nextTop === grid.scrollTop) return;
    grid.scrollLeft = nextLeft;
    grid.scrollTop = nextTop;
    measureViewport();
  }, [
    activeCell.col,
    activeCell.row,
    activeSheetId,
    gridRef,
    layout,
    measureViewport,
  ]);
}
