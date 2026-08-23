import type { SelectionState } from "@msheet/core/types";
import type { GridReadTable } from "./grid-read-types";
import type { GridClientPointHost } from "./grid-client-point";
import {
  createGridFrameModelsFromRendererInput,
  type GridFrameModels,
} from "./grid-frame-models";
import {
  createGridRootHostModel,
  type GridRootHostModel,
} from "./grid-root-host";
import type {
  GridRootInteractionControllers,
  GridRootInteractionSystem,
  GridRootWindowDragController,
} from "./grid-root-interaction-system";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import {
  createGridSurfaceResolverModel,
  type GridCellPointResolver,
  type GridSurfaceInteractionResolver,
  type GridSurfaceResolverModel,
} from "./grid-surface-interaction-resolver";
import {
  createGridSurfaceInteractionInput,
  createGridSurfaceRootInteractionSystem,
  type GridSurfaceInteractionInput,
} from "./grid-surface-interaction-model";
import type { GridRendererInput } from "./grid-renderer-input";
import {
  createGridRendererContextMenuModelFromSession,
  type GridRendererContextMenuSession,
} from "./grid-renderer-session";
import {
  createGridContextMenuViewModel,
  type GridContextMenuPlacementState,
  type GridContextMenuViewModel,
} from "./grid-context-menu-view-model";
import {
  createGridSheetOverlayViewModel,
  type GridSheetOverlayViewModel,
} from "./grid-sheet-overlay-view-model";
import type { GridFilterHeaderTarget } from "./filter-header-overlay-view-model";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";
import {
  createGridViewportCanvasModel,
  type GridViewportCanvasModel,
} from "./grid-viewport-canvas";

export type GridRendererRuntimeWindowModel = Pick<
  GridRendererInput<CanvasCellSourceReadModel, unknown>,
  "renderTransaction" | "visibleWindow"
>;

export interface GridRendererRuntimeInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
> {
  contextMenu?: GridRendererRuntimeContextMenuInput<
    TContextMenuKind,
    TContextMenuModel
  >;
  getGrid?: () => GridClientPointHost | null;
  input: GridRendererInput<
    TReadModel,
    TReadContext,
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  paintCacheKey?: unknown;
  scrollbarModel?: GridRootScrollbarModel;
}

export interface GridRendererRuntimeContextMenuInput<
  TContextMenuKind,
  TContextMenuModel,
> {
  session: GridRendererContextMenuSession<TContextMenuKind, TContextMenuModel>;
  state?: GridContextMenuPlacementState<TContextMenuKind> | null;
}

export interface GridRendererRuntimeModel<
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
> {
  contextMenu: GridContextMenuViewModel<
    TContextMenuKind,
    TContextMenuModel
  > | null;
  frameModel: GridFrameModels["frameModel"];
  frameModels: GridFrameModels;
  gridWindow: GridRendererRuntimeWindowModel;
  gridRootHostModel: GridRootHostModel;
  interactionFrameModel: GridFrameModels["interactionFrameModel"];
  sheetOverlayModel: GridSheetOverlayViewModel<
    TFilterTarget,
    TSort,
    TFilterMenu
  >;
  surfaceResolverModel: GridSurfaceResolverModel;
  viewportCanvasModel: GridViewportCanvasModel;
}

export interface GridRendererRuntimeSurfaceInteractionInput {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  interactionResolver: GridSurfaceInteractionResolver;
  rows: number;
  selection: SelectionState;
  startFillDrag: (pointerId: number) => boolean;
  startTableResizeDrag: (table: GridReadTable, pointerId: number) => boolean;
}

export interface GridRendererRuntimeSurfaceInteractionModel {
  surfaceInteraction: GridSurfaceInteractionInput;
}

export interface GridRendererRuntimeRootInteractionInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
> {
  autofillDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
  interactionControllers: GridRootInteractionControllers<
    TMouseEvent,
    TWindowMouseEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >;
  resizeDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
  tableResizeDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent,
    TWindowPointerEvent
  >;
}

export interface GridRendererRuntimeRootInteractionModel<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
> {
  rootInteractionSystem: GridRootInteractionSystem<
    TMouseEvent,
    TWindowMouseEvent,
    TKeyboardEvent,
    TPointerEvent,
    TSurfaceMouseEvent,
    TWindowPointerEvent
  >;
}

export function createGridRendererRuntimeModel<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
  TFilterTarget extends GridFilterHeaderTarget = GridFilterHeaderTarget,
  TSort = unknown,
  TFilterMenu = unknown,
  TContextMenuKind = unknown,
  TContextMenuModel = unknown,
>({
  contextMenu,
  getGrid,
  input,
  paintCacheKey,
  scrollbarModel,
}: GridRendererRuntimeInput<
  TReadModel,
  TReadContext,
  TFilterTarget,
  TSort,
  TFilterMenu,
  TContextMenuKind,
  TContextMenuModel
>): GridRendererRuntimeModel<
  TFilterTarget,
  TSort,
  TFilterMenu,
  TContextMenuKind,
  TContextMenuModel
> {
  const contextMenuModel = createGridRendererContextMenuModelFromSession(
    contextMenu?.session,
    contextMenu?.state?.kind,
  );
  const frameModels = createGridFrameModelsFromRendererInput(input);
  const gridRootHostModel = createGridRootHostModel({
    layout: input.layout,
    renderTransaction: input.renderTransaction,
  });

  return {
    contextMenu: createGridContextMenuViewModel({
      model: contextMenuModel,
      state: contextMenu?.state ?? null,
    }),
    frameModel: frameModels.frameModel,
    frameModels,
    gridWindow: {
      renderTransaction: input.renderTransaction,
      visibleWindow: input.visibleWindow,
    },
    gridRootHostModel,
    interactionFrameModel: frameModels.interactionFrameModel,
    sheetOverlayModel: createGridSheetOverlayViewModel({
      cellEditor: input.sheetOverlays.cellEditor ?? null,
      checkboxes: input.sheetOverlays.checkboxes ?? [],
      dataValidationDropdown: input.sheetOverlays.dataValidationDropdown ?? null,
      filterHeader: input.sheetOverlays.filterHeader,
      outlineControls: input.sheetOverlays.outlineControls,
      layout: input.layout,
      pivotTable: input.sheetOverlays.pivotTable,
      renderTransaction: input.renderTransaction,
      sheetObjects: input.sheetOverlays.sheetObjects,
      tableTotalRow: input.sheetOverlays.tableTotalRow,
      tableModel: input.tables,
    }),
    surfaceResolverModel: createGridSurfaceResolverModel({
      getGrid: getGrid ?? (() => null),
      interactionFrameModel: frameModels.interactionFrameModel,
    }),
    viewportCanvasModel: createGridViewportCanvasModel({
      foregroundCacheKey: input.cells.cellSource.renderKey,
      frameModel: frameModels.frameModel,
      paintCacheKey,
      scrollbarModel,
    }),
  };
}

export function createGridRendererRuntimeSurfaceInteractionModel({
  cols,
  getCellFromPoint,
  interactionResolver,
  rows,
  selection,
  startFillDrag,
  startTableResizeDrag,
}: GridRendererRuntimeSurfaceInteractionInput): GridRendererRuntimeSurfaceInteractionModel {
  return {
    surfaceInteraction: createGridSurfaceInteractionInput({
      cols,
      getCellFromPoint,
      interactionResolver,
      rows,
      selection,
      startFillDrag,
      startTableResizeDrag,
    }),
  };
}

export function createGridRendererRuntimeRootInteractionModel<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent,
>({
  autofillDragController,
  interactionControllers,
  resizeDragController,
  tableResizeDragController,
}: GridRendererRuntimeRootInteractionInput<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
>): GridRendererRuntimeRootInteractionModel<
  TMouseEvent,
  TWindowMouseEvent,
  TKeyboardEvent,
  TPointerEvent,
  TSurfaceMouseEvent,
  TWindowPointerEvent
> {
  return {
    rootInteractionSystem: createGridSurfaceRootInteractionSystem({
      autofillDragController,
      interactionControllers,
      resizeDragController,
      tableResizeDragController,
    }),
  };
}
