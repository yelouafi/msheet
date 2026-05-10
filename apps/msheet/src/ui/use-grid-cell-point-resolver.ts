import { useCallback, type RefObject } from "react";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  getGridCellAtPoint,
  type GridRenderTransaction,
} from "./spreadsheet-ui-renderer";

export type GridCellPointResolver = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridCellPointResolverOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
}

export function useGridCellPointResolver({
  gridRef,
  layout,
  renderTransaction,
}: UseGridCellPointResolverOptions): GridCellPointResolver {
  return useCallback(
    (
      clientX: number,
      clientY: number,
      clampToGrid: boolean = false,
    ) => {
      const grid = gridRef.current;
      if (!grid) return null;
      return getGridCellAtPoint({
        clampToGrid,
        layout,
        point: getLocalGridPoint(grid, clientX, clientY),
        renderTransaction,
        viewport: {
          scrollLeft: grid.scrollLeft,
          scrollTop: grid.scrollTop,
        },
      });
    },
    [gridRef, layout, renderTransaction],
  );
}

function getLocalGridPoint(
  grid: HTMLDivElement,
  clientX: number,
  clientY: number,
): { x: number; y: number } {
  const rect = grid.getBoundingClientRect();
  return {
    x: clientX - rect.left,
    y: clientY - rect.top,
  };
}
