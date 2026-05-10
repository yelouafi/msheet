import { useCallback, useMemo, type RefObject } from "react";
import {
  getGridClientPoint,
  getGridClientX,
  getGridClientY,
  getGridViewportScrollSnapshot,
} from "./grid-client-point";
import type { GridFrameSourceSnapshot } from "./grid-frame-snapshot";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import {
  getSheetPointFromGridPoint,
  resolveGridBodyOverlayHit,
  resolveGridCellHit,
  resolveGridColumnHeaderAtPoint,
  resolveGridHeaderHit,
  resolveGridRowHeaderAtPoint,
  resolveGridTableSelectionHit,
  type GridInteractionBodyOverlayHit,
  type GridHeaderHit,
  type GridRenderTransaction,
  type SheetPoint,
  type TableResizePreview,
  type TableSelectionHit,
} from "./spreadsheet-ui-renderer";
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

export function useGridSheetPointResolver({
  gridRef,
  renderTransaction,
}: UseGridSheetPointResolverOptions): GridSheetPointResolver {
  return useCallback<GridSheetPointResolver>((clientX, clientY) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return getSheetPointFromGridPoint({
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, renderTransaction]);
}

interface UseGridInteractionResolverOptions {
  getSheetPointFromPoint: GridSheetPointResolver;
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  renderTransaction: GridRenderTransaction;
  source: GridFrameSourceSnapshot;
  tableResizePreview: TableResizePreview | null;
}

export function useGridInteractionResolver({
  getSheetPointFromPoint,
  gridRef,
  layout,
  renderTransaction,
  source,
  tableResizePreview,
}: UseGridInteractionResolverOptions): GridInteractionResolver {
  const getCellFromPoint = useCallback<GridCellPointResolver>((
    clientX,
    clientY,
    clampToGrid = false,
  ) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return resolveGridCellHit({
      clampToGrid,
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, layout, renderTransaction]);

  const getBodyOverlayHit = useCallback((
    clientX: number,
    clientY: number,
  ): GridInteractionBodyOverlayHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    return resolveGridBodyOverlayHit({
      fillModel: source.fillModel,
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      tableModel: source.tableModel,
      tableResizePreview,
    });
  }, [
    gridRef,
    layout,
    renderTransaction,
    source.fillModel,
    source.tableModel,
    tableResizePreview,
  ]);

  const getTableSelectionHit = useCallback((
    clientX: number,
    clientY: number,
    clickCount: number,
  ): TableSelectionHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    return resolveGridTableSelectionHit({
      clickCount,
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      tableModel: source.tableModel,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, layout, renderTransaction, source.tableModel]);

  const getHeaderHit = useCallback((clientX: number, clientY: number): GridHeaderHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    return resolveGridHeaderHit({
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, layout, renderTransaction]);

  const getColumnHeaderFromPoint = useCallback((clientX: number, clampToGrid = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return resolveGridColumnHeaderAtPoint({
      clampToGrid,
      layout,
      point: { x: getGridClientX(grid, clientX), y: 0 },
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, layout, renderTransaction]);

  const getRowHeaderFromPoint = useCallback((clientY: number, clampToGrid = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return resolveGridRowHeaderAtPoint({
      clampToGrid,
      layout,
      point: { x: 0, y: getGridClientY(grid, clientY) },
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
  }, [gridRef, layout, renderTransaction]);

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
