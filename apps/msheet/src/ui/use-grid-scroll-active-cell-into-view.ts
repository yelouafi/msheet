import { useLayoutEffect, type RefObject } from "react";
import { applyGridRootScrollElementCommand } from "./grid-dom-bridge";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridRootScrollIntoViewController } from "./spreadsheet-ui-renderer";
import type { GridRootScrollController } from "./use-grid-root-interaction-system";

interface UseGridScrollActiveCellIntoViewOptions {
  activeCell: CellCoord;
  activeSheetId: string;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  scrollController: GridRootScrollController;
  scrollIntoViewController: GridRootScrollIntoViewController;
}

export function useGridScrollActiveCellIntoView({
  activeCell,
  activeSheetId,
  gridRef,
  layout,
  scrollController,
  scrollIntoViewController,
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
    const command = scrollIntoViewController.resolveScrollIntoViewCommand({
      currentScroll: {
        scrollLeft: grid.scrollLeft,
        scrollTop: grid.scrollTop,
      },
      targetRect: {
        height: bottom - top,
        left,
        top,
        width: right - left,
      },
      viewportSize: {
        height: grid.clientHeight || rect.height,
        width: grid.clientWidth || rect.width,
      },
    });

    applyGridRootScrollElementCommand({
      command,
      host: grid,
      scrollController,
    });
  }, [
    activeCell.col,
    activeCell.row,
    activeSheetId,
    gridRef,
    layout,
    scrollController,
    scrollIntoViewController,
  ]);
}
