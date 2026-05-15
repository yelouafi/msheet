import { useMemo, type RefObject } from "react";
import type {
  CellReadContext,
  CellReadModel,
  SpreadsheetTable,
} from "./spreadsheet-ui-session";
import type { GridContextMenuRuntimeState } from "./grid-context-menu-types";
import type {
  GridRendererInput,
  GridWindowModel,
  GridFrameFillPreview,
  TableResizePreview,
} from "./spreadsheet-ui-renderer";
import {
  createGridRendererRuntimeRootInteractionModel,
  createGridRendererRuntimeSurfaceInteractionModel,
} from "./spreadsheet-ui-renderer";
import {
  useGridSurfacePointResolverModel,
  type GridInteractionResolver,
  type GridSurfacePointResolverModel,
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
  interactionResolver: GridInteractionResolver;
  onCloseContextMenu: () => void;
  onOpenContextMenu: (state: GridContextMenuRuntimeState) => void;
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
  setFillPreview: (preview: GridFrameFillPreview | null) => void;
  setTableResizePreview: (preview: TableResizePreview | null) => void;
}

export type GridSurfacePointModel = GridSurfacePointResolverModel;

export interface GridSurfaceInteractionModel {
  rootInteractionSystem: GridRootInteractionSystem;
}

export interface GridSurfaceDragModel {
  autofillDragController: ReturnType<typeof useGridAutofillDrag>;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
  tableResizeDragController: ReturnType<typeof useTableResizeDrag>;
}

export function useGridSurfacePointModel({
  gridRef,
  gridWindow,
  layout,
}: UseGridSurfacePointModelInput): GridSurfacePointModel {
  return useGridSurfacePointResolverModel({
    gridWindow,
    gridRef,
    layout,
  });
}

export function useGridSurfaceDragModel({
  gridRef,
  layout,
  pointModel,
  setFillPreview,
  setTableResizePreview,
}: UseGridSurfaceDragModelInput): GridSurfaceDragModel {
  const tableResizeDragController = useTableResizeDrag({
    getSheetPointFromPoint: pointModel.getSheetPointFromPoint,
    gridRef,
    layout,
    setTableResizePreview,
  });
  const autofillDragController = useGridAutofillDrag({
    gridRef,
    getCellFromPoint: pointModel.getCellFromPoint,
    setFillPreview,
  });

  return useMemo(
    () => ({
      autofillDragController,
      startFillDrag: autofillDragController.startFillDrag,
      startTableResizeDrag: tableResizeDragController.startTableResizeDrag,
      tableResizeDragController,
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
  interactionResolver,
  onCloseContextMenu,
  onOpenContextMenu,
  pointModel,
  rendererInput,
  resizeController,
  resizeDragController,
  rows,
}: UseGridSurfaceInteractionModelInput): GridSurfaceInteractionModel {
  const surfaceInteractionModel = useMemo(
    () => createGridRendererRuntimeSurfaceInteractionModel({
      cols,
      getCellFromPoint: pointModel.getCellFromPoint,
      input: rendererInput,
      interactionResolver,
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
    surfaceInteraction: surfaceInteractionModel.surfaceInteraction,
    onCloseContextMenu,
    onOpenContextMenu,
    resizeController,
  });
  return useMemo(
    () => createGridRendererRuntimeRootInteractionModel({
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
}
