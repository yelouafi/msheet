import { useMemo, type RefObject } from "react";
import {
  createGridSurfaceCellPointResolver,
  createGridSurfaceInteractionResolver,
  createGridSurfaceSheetPointResolver,
  type GridCellPointResolver,
  type GridSheetPointResolver,
  type GridSurfaceInteractionResolver,
} from "./grid-surface-interaction-resolver";
import type {
  GridInteractionFrameModel,
  GridRenderTransaction,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";

export type {
  GridCellPointResolver,
  GridSheetPointResolver,
  GridSurfaceInteractionResolver as GridInteractionResolver,
} from "./grid-surface-interaction-resolver";

interface UseGridSheetPointResolverOptions {
  gridRef: RefObject<HTMLDivElement | null>;
  renderTransaction: GridRenderTransaction;
}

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
  return useMemo(
    () => createGridSurfaceCellPointResolver({
      getGrid: () => gridRef.current,
      layout,
      renderTransaction,
    }),
    [gridRef, layout, renderTransaction],
  );
}

export function useGridSheetPointResolver({
  gridRef,
  renderTransaction,
}: UseGridSheetPointResolverOptions): GridSheetPointResolver {
  return useMemo(
    () => createGridSurfaceSheetPointResolver({
      getGrid: () => gridRef.current,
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

export function useGridInteractionResolver({
  getSheetPointFromPoint,
  gridRef,
  interactionFrameModel,
}: UseGridInteractionResolverOptions): GridSurfaceInteractionResolver {
  return useMemo(
    () => createGridSurfaceInteractionResolver({
      getGrid: () => gridRef.current,
      getSheetPointFromPoint,
      interactionFrameModel,
    }),
    [getSheetPointFromPoint, gridRef, interactionFrameModel],
  );
}
