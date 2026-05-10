import { useCallback, type RefObject } from "react";
import {
  getGridClientPoint,
  getGridViewportScrollSnapshot,
} from "./grid-client-point";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  hitTestGridInteraction,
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
      const hit = hitTestGridInteraction({
        cell: { clampToGrid },
        layout,
        point: getGridClientPoint(grid, clientX, clientY),
        renderTransaction,
        viewport: getGridViewportScrollSnapshot(grid),
      });
      return hit?.kind === "cell" ? hit.cell : null;
    },
    [gridRef, layout, renderTransaction],
  );
}
