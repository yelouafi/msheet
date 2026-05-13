import { useMemo, type RefObject } from "react";
import type {
  CellReadContext,
  CellReadModel,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import type {
  GridInteractionFrameModel,
  GridRendererSnapshot,
  GridWindowModel,
} from "./spreadsheet-ui-renderer";
import {
  useGridCellPointResolver,
  useGridInteractionResolver,
  useGridSheetPointResolver,
  type GridCellPointResolver,
  type GridSheetPointResolver,
} from "./use-grid-interaction-resolver";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import type { GridSurfaceInteractionInput } from "./use-grid-surface-controller";

interface UseGridSurfacePointModelInput {
  gridRef: RefObject<HTMLDivElement | null>;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
}

interface UseGridSurfaceInteractionModelInput {
  cols: number;
  gridRef: RefObject<HTMLDivElement | null>;
  interactionFrameModel: GridInteractionFrameModel;
  pointModel: GridSurfacePointModel;
  rendererSnapshot: GridRendererSnapshot<CellReadModel, CellReadContext>;
  rows: number;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
}

export interface GridSurfacePointModel {
  getCellFromPoint: GridCellPointResolver;
  getSheetPointFromPoint: GridSheetPointResolver;
}

export interface GridSurfaceInteractionModel {
  surfaceInteraction: GridSurfaceInteractionInput;
}

export function useGridSurfacePointModel({
  gridRef,
  gridWindow,
  layout,
}: UseGridSurfacePointModelInput): GridSurfacePointModel {
  const getSheetPointFromPoint = useGridSheetPointResolver({
    gridWindow,
    gridRef,
  });
  const getCellFromPoint = useGridCellPointResolver({
    gridWindow,
    gridRef,
    layout,
  });

  return useMemo(
    () => ({
      getCellFromPoint,
      getSheetPointFromPoint,
    }),
    [
      getCellFromPoint,
      getSheetPointFromPoint,
    ],
  );
}

export function useGridSurfaceInteractionModel({
  cols,
  gridRef,
  interactionFrameModel,
  pointModel,
  rendererSnapshot,
  rows,
  startFillDrag,
  startTableResizeDrag,
}: UseGridSurfaceInteractionModelInput): GridSurfaceInteractionModel {
  const interactionResolver = useGridInteractionResolver({
    getSheetPointFromPoint: pointModel.getSheetPointFromPoint,
    gridRef,
    interactionFrameModel,
  });
  const selection = rendererSnapshot.overlays.fill.selection;
  const surfaceInteraction = useMemo<GridSurfaceInteractionInput>(
    () => ({
      cols,
      getCellFromPoint: pointModel.getCellFromPoint,
      interactionResolver,
      rows,
      selection,
      startFillDrag,
      startTableResizeDrag,
    }),
    [
      cols,
      interactionResolver,
      pointModel.getCellFromPoint,
      rows,
      selection,
      startFillDrag,
      startTableResizeDrag,
    ],
  );

  return useMemo(
    () => ({
      surfaceInteraction,
    }),
    [surfaceInteraction],
  );
}
