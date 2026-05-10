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
  getGridHeaderColumnAtPoint,
  getGridHeaderRowAtPoint,
  getSheetPointFromGridPoint,
  hitTestGridInteraction,
  type GridHeaderHit,
  type GridInteractionHit,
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

export type GridBodyOverlayHit = Extract<
  GridInteractionHit,
  { kind: "fill-handle" | "table-resize" }
>;

export type GridSheetPointResolver = (
  clientX: number,
  clientY: number,
) => SheetPoint | null;

export interface GridInteractionResolver {
  getBodyOverlayHit: (clientX: number, clientY: number) => GridBodyOverlayHit | null;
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

    const hit = hitTestGridInteraction({
      cell: { clampToGrid },
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
    return hit?.kind === "cell" ? hit.cell : null;
  }, [gridRef, layout, renderTransaction]);

  const getBodyOverlayHit = useCallback((clientX: number, clientY: number): GridBodyOverlayHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    const hit = hitTestGridInteraction({
      fillHandle: source.fillModel.editingCell ? false : {
        selection: source.fillModel.selection,
      },
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      tableResize: source.tableModel.editingCell ? false : {
        activeCell: source.tableModel.activeCell,
        activeSheetId: source.tableModel.activeSheetId,
        preview: tableResizePreview,
        tables: source.tableModel.tables,
      },
    });
    return hit?.kind === "table-resize" || hit?.kind === "fill-handle" ? hit : null;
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

    const hit = hitTestGridInteraction({
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      tableSelection: {
        activeSheetId: source.tableModel.activeSheetId,
        clickCount,
        tables: source.tableModel.tables,
      },
      viewport: getGridViewportScrollSnapshot(grid),
    });
    return hit?.kind === "table-selection" ? hit.tableSelection : null;
  }, [gridRef, layout, renderTransaction, source.tableModel]);

  const getHeaderHit = useCallback((clientX: number, clientY: number): GridHeaderHit | null => {
    const grid = gridRef.current;
    if (!grid) return null;

    const hit = hitTestGridInteraction({
      header: true,
      layout,
      point: getGridClientPoint(grid, clientX, clientY),
      renderTransaction,
      viewport: getGridViewportScrollSnapshot(grid),
    });
    return hit?.kind === "header" ? hit.header : null;
  }, [gridRef, layout, renderTransaction]);

  const getColumnHeaderFromPoint = useCallback((clientX: number, clampToGrid = false) => {
    const grid = gridRef.current;
    if (!grid) return null;

    return getGridHeaderColumnAtPoint({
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

    return getGridHeaderRowAtPoint({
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
