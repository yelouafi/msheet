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
      getGrid: () => gridRef.current,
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
