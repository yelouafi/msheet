import { useCallback, type RefObject } from "react";
import { getCellFromClientPoint } from "./layout/sheet-layout";
import type { CellCoord } from "./spreadsheet-ui-session";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { FreezePaneMetrics } from "./freeze-pane-layout";

export type GridCellPointResolver = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

interface UseGridCellPointResolverOptions {
  freeze: Pick<FreezePaneMetrics, "height" | "width">;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
}

export function useGridCellPointResolver({
  freeze,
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
      return getCellFromClientPoint(layout, grid, clientX, clientY, clampToGrid, freeze);
    },
    [freeze, gridRef, layout],
  );
}
