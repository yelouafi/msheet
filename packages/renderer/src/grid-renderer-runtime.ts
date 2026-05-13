import type { SpreadsheetTable } from "@msheet/core/types";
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
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";
import {
  createGridViewportCanvasModel,
  type GridViewportCanvasModel,
} from "./grid-viewport-canvas";

export interface GridRendererRuntimeInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  getGrid: () => GridClientPointHost | null;
  input: GridRendererInput<TReadModel, TReadContext>;
  paintCacheKey?: unknown;
  scrollbarModel?: GridRootScrollbarModel;
}

export interface GridRendererRuntimeModel {
  frameModel: GridFrameModels["frameModel"];
  frameModels: GridFrameModels;
  gridRootHostModel: GridRootHostModel;
  interactionFrameModel: GridFrameModels["interactionFrameModel"];
  surfaceResolverModel: GridSurfaceResolverModel;
  viewportCanvasModel: GridViewportCanvasModel;
}

export interface GridRendererRuntimeSurfaceInteractionInput<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
> {
  cols: number;
  getCellFromPoint: GridCellPointResolver;
  input: GridRendererInput<TReadModel, TReadContext>;
  interactionResolver: GridSurfaceInteractionResolver;
  rows: number;
  startFillDrag: () => boolean;
  startTableResizeDrag: (table: SpreadsheetTable) => boolean;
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
    TKeyboardEvent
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
    TKeyboardEvent
  >;
  tableResizeDragController: GridRootWindowDragController<
    TWindowMouseEvent,
    TKeyboardEvent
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
>({
  getGrid,
  input,
  paintCacheKey,
  scrollbarModel,
}: GridRendererRuntimeInput<TReadModel, TReadContext>): GridRendererRuntimeModel {
  const frameModels = createGridFrameModelsFromRendererInput(input);
  const gridRootHostModel = createGridRootHostModel({
    layout: input.layout,
    renderTransaction: input.renderTransaction,
  });

  return {
    frameModel: frameModels.frameModel,
    frameModels,
    gridRootHostModel,
    interactionFrameModel: frameModels.interactionFrameModel,
    surfaceResolverModel: createGridSurfaceResolverModel({
      getGrid,
      interactionFrameModel: frameModels.interactionFrameModel,
    }),
    viewportCanvasModel: createGridViewportCanvasModel({
      frameModel: frameModels.frameModel,
      paintCacheKey,
      scrollbarModel,
    }),
  };
}

export function createGridRendererRuntimeSurfaceInteractionModel<
  TReadModel extends CanvasCellSourceReadModel,
  TReadContext,
>({
  cols,
  getCellFromPoint,
  input,
  interactionResolver,
  rows,
  startFillDrag,
  startTableResizeDrag,
}: GridRendererRuntimeSurfaceInteractionInput<
  TReadModel,
  TReadContext
>): GridRendererRuntimeSurfaceInteractionModel {
  return {
    surfaceInteraction: createGridSurfaceInteractionInput({
      cols,
      getCellFromPoint,
      interactionResolver,
      rendererInput: input,
      rows,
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
