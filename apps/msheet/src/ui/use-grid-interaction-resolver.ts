import { useMemo, type RefObject } from "react";
import {
  createGridSurfaceCellPointResolver,
  createGridSurfaceInteractionResolver,
  createGridSurfaceSheetPointResolver,
  type GridCellPointResolver,
  type GridInteractionFrameModel,
  type GridSheetPointResolver,
  type GridSurfaceInteractionResolver,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

export type {
  GridCellPointResolver,
  GridSheetPointResolver,
  GridSurfaceInteractionResolver as GridInteractionResolver,
} from "./spreadsheet-ui-renderer";

interface UseGridSheetPointResolverOptions {
  gridWindow: GridWindowModel;
  gridRef: RefObject<HTMLDivElement | null>;
}

interface UseGridCellPointResolverOptions {
  gridWindow: GridWindowModel;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
}

export function useGridCellPointResolver({
  gridWindow,
  gridRef,
  layout,
}: UseGridCellPointResolverOptions): GridCellPointResolver {
  const { renderTransaction } = gridWindow;

  return useMemo(
    () => createGridSurfaceCellPointResolver({
      getGrid: () => getGridVirtualScrollHost(
        gridRef.current,
        renderTransaction.viewport,
      ),
      layout,
      renderTransaction,
    }),
    [gridRef, layout, renderTransaction],
  );
}

export function useGridSheetPointResolver({
  gridWindow,
  gridRef,
}: UseGridSheetPointResolverOptions): GridSheetPointResolver {
  const { renderTransaction } = gridWindow;

  return useMemo(
    () => createGridSurfaceSheetPointResolver({
      getGrid: () => getGridVirtualScrollHost(
        gridRef.current,
        renderTransaction.viewport,
      ),
      renderTransaction,
    }),
    [gridRef, renderTransaction],
  );
}

interface UseGridInteractionResolverOptions {
  getSheetPointFromPoint: GridSheetPointResolver;
  gridRef: RefObject<HTMLDivElement | null>;
  interactionFrameModel: GridInteractionFrameModel;
}

type GridVirtualScrollViewport = Pick<
  GridWindowModel["renderTransaction"]["viewport"],
  "scrollLeft" | "scrollTop"
>;

export function useGridInteractionResolver({
  getSheetPointFromPoint,
  gridRef,
  interactionFrameModel,
}: UseGridInteractionResolverOptions): GridSurfaceInteractionResolver {
  return useMemo(
    () => createGridSurfaceInteractionResolver({
      getGrid: () => getGridVirtualScrollHost(
        gridRef.current,
        interactionFrameModel.renderTransaction.viewport,
      ),
      getSheetPointFromPoint,
      interactionFrameModel,
    }),
    [getSheetPointFromPoint, gridRef, interactionFrameModel],
  );
}

function getGridVirtualScrollHost(
  grid: HTMLDivElement | null,
  viewport: GridVirtualScrollViewport,
) {
  if (!grid) return null;

  return {
    getBoundingClientRect: () => grid.getBoundingClientRect(),
    scrollLeft: viewport.scrollLeft,
    scrollTop: viewport.scrollTop,
  };
}
