import { useMemo, type RefObject } from "react";
import {
  createGridVirtualScrollPointHost,
  createGridSurfacePointResolverModel,
  type GridSurfacePointResolverModel,
  type GridWindowModel,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

export type {
  GridCellPointResolver,
  GridSheetPointResolver,
  GridSurfaceInteractionResolver as GridInteractionResolver,
  GridSurfacePointResolverModel,
} from "./spreadsheet-ui-renderer";

interface UseGridSurfacePointResolverModelOptions {
  gridWindow: GridWindowModel;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
}

export function useGridSurfacePointResolverModel({
  gridWindow,
  gridRef,
  layout,
}: UseGridSurfacePointResolverModelOptions): GridSurfacePointResolverModel {
  const { renderTransaction } = gridWindow;

  return useMemo(
    () => createGridSurfacePointResolverModel({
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

const getGridVirtualScrollHost = createGridVirtualScrollPointHost;
