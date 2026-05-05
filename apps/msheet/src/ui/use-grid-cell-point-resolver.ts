import { useCallback, type RefObject } from "react";
import { getCellFromClientPoint } from "./layout/sheet-layout";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

export type GridCellPointResolver = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridCellPointResolverOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
}

export function useGridCellPointResolver({
  gridRef,
  layout,
}: UseGridCellPointResolverOptions): GridCellPointResolver {
  return useCallback(
    (
      clientX: number,
      clientY: number,
      clampToGrid: boolean = false,
    ) => {
      const grid = gridRef.current;
      if (!grid) return null;
      return getCellFromClientPoint(layout, grid, clientX, clientY, clampToGrid);
    },
    [gridRef, layout],
  );
}
