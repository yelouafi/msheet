import { useMemo, type RefObject } from "react";
import type {
  CellReadContext,
  CellReadModel,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import type {
  GridInteractionFrameModel,
  GridFrameFillPreview,
  GridRendererSnapshot,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import {
  useGridCellPointResolver,
  useGridInteractionResolver,
  useGridSheetPointResolver,
  type GridCellPointResolver,
  type GridSheetPointResolver,
} from "./use-grid-interaction-resolver";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
import type { GridSurfaceInteractionInput } from "./use-grid-surface-controller";
import { useTableResizeDrag } from "./use-table-resize-drag";

interface UseGridSurfacePointModelInput {
  gridRef: RefObject<HTMLDivElement | null>;
  gridWindow: GridWindowModel;
  layout: GridLayoutMetrics;
}

interface UseGridSurfaceInteractionModelInput {
  cols: number;
  dragModel: GridSurfaceDragModel;
  gridRef: RefObject<HTMLDivElement | null>;
  interactionFrameModel: GridInteractionFrameModel;
  pointModel: GridSurfacePointModel;
  rendererSnapshot: GridRendererSnapshot<CellReadModel, CellReadContext>;
  rows: number;
}

interface UseGridSurfaceDragModelInput {
  gridRef: RefObject<HTMLDivElement | null>;
  layout: GridLayoutMetrics;
  pointModel: GridSurfacePointModel;
}

export interface GridSurfacePointModel {
  getCellFromPoint: GridCellPointResolver;
  getSheetPointFromPoint: GridSheetPointResolver;
}

export interface GridSurfaceInteractionModel {
  surfaceInteraction: GridSurfaceInteractionInput;
}

export interface GridSurfaceDragModel {
  autofillDragController: ReturnType<typeof useGridAutofillDrag>;
  fillPreview: GridFrameFillPreview | null;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
  tableResizeDragController: ReturnType<typeof useTableResizeDrag>;
  tableResizePreview: TableResizePreview | null;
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

export function useGridSurfaceDragModel({
  gridRef,
  layout,
  pointModel,
}: UseGridSurfaceDragModelInput): GridSurfaceDragModel {
  const tableResizeDragController = useTableResizeDrag({
    getSheetPointFromPoint: pointModel.getSheetPointFromPoint,
    gridRef,
    layout,
  });
  const autofillDragController = useGridAutofillDrag({
    gridRef,
    getCellFromPoint: pointModel.getCellFromPoint,
  });

  return useMemo(
    () => ({
      autofillDragController,
      fillPreview: autofillDragController.fillPreview,
      startFillDrag: autofillDragController.startFillDrag,
      startTableResizeDrag: tableResizeDragController.startTableResizeDrag,
      tableResizeDragController,
      tableResizePreview: tableResizeDragController.tableResizePreview,
    }),
    [
      autofillDragController,
      tableResizeDragController,
    ],
  );
}

export function useGridSurfaceInteractionModel({
  cols,
  dragModel,
  gridRef,
  interactionFrameModel,
  pointModel,
  rendererSnapshot,
  rows,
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
      startFillDrag: dragModel.startFillDrag,
      startTableResizeDrag: dragModel.startTableResizeDrag,
    }),
    [
      cols,
      dragModel.startFillDrag,
      dragModel.startTableResizeDrag,
      interactionResolver,
      pointModel.getCellFromPoint,
      rows,
      selection,
    ],
  );

  return useMemo(
    () => ({
      surfaceInteraction,
    }),
    [surfaceInteraction],
  );
}
