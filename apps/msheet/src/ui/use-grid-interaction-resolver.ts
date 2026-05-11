import { useCallback, useMemo, type RefObject } from "react";
import {
  getGridClientPoint,
  getGridClientX,
  getGridClientY,
  getGridViewportScrollSnapshot,
} from "./grid-client-point";
import { gridInteractionController } from "./grid-interaction-controller";
import { gridRenderController } from "./grid-render-controller";
import {
  type GridInteractionBodyOverlayHit,
  type GridInteractionFrameModel,
  type GridHeaderHit,
  type GridRenderTransaction,
  type SheetPoint,
  type TableSelectionHit,
} from "./spreadsheet-ui-renderer";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { CellCoord } from "./spreadsheet-ui-session";

export type GridCellPointResolver = (
  clientX: number,
  clientY: number,
  clampToGrid?: boolean,
) => CellCoord | null;

export type GridSheetPointResolver = (
  clientX: number,
  clientY: number,
) => SheetPoint | null;

export interface GridInteractionResolver {
  getBodyOverlayHit: (clientX: number, clientY: number) => GridInteractionBodyOverlayHit | null;
  getCellFromPoint: GridCellPointResolver;
  getColumnHeaderFromPoint: (clientX: number, clampToGrid?: boolean) => number | null;
  getHeaderHit: (clientX: number, clientY: number) => GridHeaderHit | null;
  getRowHeaderFromPoint: (clientY: number, clampToGrid?: boolean) => number | null;
  getTableSelectionHit: (
    clientX: number,
    clientY: number,
    clickCount: number,
  ) => TableSelectionHit | null;
  getSheetPointFromPoint: GridSheetPointResolver;
}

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
  return useCallback<GridCellPointResolver>((
    clientX,
    clientY,
    clampToGrid = false,
  ) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridInteractionController.resolveCellHit({
      clampToGrid,
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, layout, renderTransaction]);
}

export function useGridSheetPointResolver({
  gridRef,
  renderTransaction,
}: UseGridSheetPointResolverOptions): GridSheetPointResolver {
  return useCallback<GridSheetPointResolver>((clientX, clientY) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridRenderController.getSheetPointFromGridPoint({
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, renderTransaction]);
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
}: UseGridInteractionResolverOptions): GridInteractionResolver {
  const getCellFromPoint = useCallback<GridCellPointResolver>((
    clientX,
    clientY,
    clampToGrid = false,
  ) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridInteractionController.resolveFrameCellHit({
      clampToGrid,
      frameModel: interactionFrameModel,
      point: getGridClientPoint(grid, clientX, clientY),
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, interactionFrameModel]);

  const getBodyOverlayHit = useCallback((
    clientX: number,
    clientY: number,
  ): GridInteractionBodyOverlayHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridInteractionController.resolveFrameBodyOverlayHit({
      frameModel: interactionFrameModel,
      point: getGridClientPoint(grid, clientX, clientY),
    });
  }, [gridRef, interactionFrameModel]);

  const getTableSelectionHit = useCallback((
    clientX: number,
    clientY: number,
    clickCount: number,
  ): TableSelectionHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridInteractionController.resolveFrameTableSelectionHit({
      clickCount,
      frameModel: interactionFrameModel,
      point: getGridClientPoint(grid, clientX, clientY),
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, interactionFrameModel]);

  const getHeaderHit = useCallback((clientX: number, clientY: number): GridHeaderHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridInteractionController.resolveFrameHeaderHit({
      frameModel: interactionFrameModel,
      point: getGridClientPoint(grid, clientX, clientY),
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, interactionFrameModel]);

  const getColumnHeaderFromPoint = useCallback((clientX: number, clampToGrid = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridInteractionController.resolveFrameColumnHeaderAtPoint({
      clampToGrid,
      frameModel: interactionFrameModel,
      point: { x: getGridClientX(grid, clientX), y: 0 },
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, interactionFrameModel]);

  const getRowHeaderFromPoint = useCallback((clientY: number, clampToGrid = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return gridInteractionController.resolveFrameRowHeaderAtPoint({
      clampToGrid,
      frameModel: interactionFrameModel,
      point: { x: 0, y: getGridClientY(grid, clientY) },
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, interactionFrameModel]);

  return useMemo(() => ({
    getBodyOverlayHit,
    getCellFromPoint,
    getColumnHeaderFromPoint,
    getHeaderHit,
    getRowHeaderFromPoint,
    getSheetPointFromPoint,
    getTableSelectionHit,
  }), [
    getBodyOverlayHit,
    getCellFromPoint,
    getColumnHeaderFromPoint,
    getHeaderHit,
    getRowHeaderFromPoint,
    getSheetPointFromPoint,
    getTableSelectionHit,
  ]);
}
