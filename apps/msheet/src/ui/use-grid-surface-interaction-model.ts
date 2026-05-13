import { useMemo, type RefObject } from "react";
import type {
  CellReadContext,
  CellReadModel,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import type { GridContextMenuState } from "./grid-context-menu-types";
import type {
  GridInteractionFrameModel,
  GridFrameFillPreview,
  GridRendererInput,
  GridWindowModel,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import {
  createGridSurfaceInteractionInput,
  createGridSurfaceRootInteractionSystem,
  type GridSurfaceInteractionInput,
} from "./spreadsheet-ui-renderer";
import {
  useGridCellPointResolver,
  useGridInteractionResolver,
  useGridSheetPointResolver,
  type GridCellPointResolver,
  type GridSheetPointResolver,
} from "./use-grid-interaction-resolver";
import {
  useGridInteractionControllers,
} from "./use-grid-interaction-controllers";
import type { GridHeaderResizeController } from "./use-grid-header-interactions";
import {
  type GridRootInteractionSystem,
  type GridRootWindowDragController,
} from "./grid-root-interaction-types";
import type { GridLayoutMetrics } from "./spreadsheet-ui-layout";
import { useGridAutofillDrag } from "./use-grid-autofill-drag";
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
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuState) => void;
  pointModel: GridSurfacePointModel;
  rendererInput: GridRendererInput<CellReadModel, CellReadContext>;
  resizeController: GridHeaderResizeController;
  resizeDragController: GridRootWindowDragController;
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
  rootInteractionSystem: GridRootInteractionSystem;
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
  onCloseContextMenu,
  onOpenContextMenu,
  pointModel,
  rendererInput,
  resizeController,
  resizeDragController,
  rows,
}: UseGridSurfaceInteractionModelInput): GridSurfaceInteractionModel {
  const interactionResolver = useGridInteractionResolver({
    getSheetPointFromPoint: pointModel.getSheetPointFromPoint,
    gridRef,
    interactionFrameModel,
  });
  const surfaceInteraction = useMemo<GridSurfaceInteractionInput>(
    () => createGridSurfaceInteractionInput({
      cols,
      getCellFromPoint: pointModel.getCellFromPoint,
      interactionResolver,
      rendererInput,
      rows,
      startFillDrag: dragModel.startFillDrag,
      startTableResizeDrag: dragModel.startTableResizeDrag,
    }),
    [
      cols,
      dragModel.startFillDrag,
      dragModel.startTableResizeDrag,
      interactionResolver,
      pointModel.getCellFromPoint,
      rendererInput,
      rows,
    ],
  );
  const interactionControllers = useGridInteractionControllers({
    gridRef,
    surfaceInteraction,
    onCloseContextMenu,
    onOpenContextMenu,
    resizeController,
  });
  const rootInteractionSystem = useMemo(
    () => createGridSurfaceRootInteractionSystem({
      autofillDragController: dragModel.autofillDragController,
      interactionControllers,
      resizeDragController,
      tableResizeDragController: dragModel.tableResizeDragController,
    }),
    [
      dragModel.autofillDragController,
      dragModel.tableResizeDragController,
      interactionControllers,
      resizeDragController,
    ],
  );

  return useMemo(
    () => ({
      rootInteractionSystem,
    }),
    [rootInteractionSystem],
  );
}
