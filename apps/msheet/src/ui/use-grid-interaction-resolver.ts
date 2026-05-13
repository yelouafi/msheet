import { useMemo, type RefObject } from "react";
import {
  createGridVirtualScrollPointHost,
  createGridSurfacePointResolverModel,
  createGridSurfaceResolverModel,
  type GridInteractionFrameModel,
  type GridSurfaceInteractionResolver,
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

interface UseGridInteractionResolverOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  interactionFrameModel: GridInteractionFrameModel;
}

export function useGridInteractionResolver({
  gridRef,
  interactionFrameModel,
}: UseGridInteractionResolverOptions): GridSurfaceInteractionResolver {
  return useMemo(
    () => createGridSurfaceResolverModel({
      getGrid: () => getGridVirtualScrollHost(
        gridRef.current,
        interactionFrameModel.renderTransaction.viewport,
      ),
      interactionFrameModel,
    }).interactionResolver,
    [gridRef, interactionFrameModel],
  );
}

const getGridVirtualScrollHost = createGridVirtualScrollPointHost;
