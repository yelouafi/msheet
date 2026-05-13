import type { GridClientPointHost } from "./grid-client-point";
import {
  createGridFrameModelsFromRendererInput,
  type GridFrameModels,
} from "./grid-frame-models";
import {
  createGridRootHostModel,
  type GridRootHostModel,
} from "./grid-root-host";
import type { GridRootScrollbarModel } from "./grid-root-scrollbar-model";
import {
  createGridSurfaceResolverModel,
  type GridSurfaceResolverModel,
} from "./grid-surface-interaction-resolver";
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
