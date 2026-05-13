import {
  createGridRendererRuntimeModel,
  type GridRendererRuntimeInput,
  type GridRendererRuntimeModel,
} from "./grid-renderer-runtime";
import type { GridCanvasSurface } from "./canvas";
import {
  createGridViewportCanvasSurfaceController,
  type GridViewportCanvasPixelRatioProvider,
  type GridViewportCanvasSurfaceController,
} from "./grid-viewport-canvas";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";

export type GridRuntimeStatus = "idle" | "mounted" | "disposed";

export interface GridRuntimeMountInput<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement,
> {
  canvasElement?: TCanvasElement | null;
  overlayHostElement?: TOverlayHostElement | null;
  rootElement?: TRootElement | null;
}

export interface GridRuntimeSnapshot<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement,
> {
  canvasElement: TCanvasElement | null;
  overlayHostElement: TOverlayHostElement | null;
  rendererModel: GridRendererRuntimeModel | null;
  rootElement: TRootElement | null;
  status: GridRuntimeStatus;
}

export interface GridRuntimeOptions {
  getPixelRatio?: GridViewportCanvasPixelRatioProvider;
}

export interface GridRuntime<
  TRootElement = unknown,
  TCanvasElement extends GridCanvasSurface = GridCanvasSurface,
  TOverlayHostElement = unknown,
> {
  attachCanvasElement: (element: TCanvasElement | null) => void;
  attachOverlayHostElement: (element: TOverlayHostElement | null) => void;
  attachRootElement: (element: TRootElement | null) => void;
  dispose: () => void;
  getRendererModel: () => GridRendererRuntimeModel | null;
  getSnapshot: () => GridRuntimeSnapshot<
    TRootElement,
    TCanvasElement,
    TOverlayHostElement
  >;
  mount: (
    input?: GridRuntimeMountInput<
      TRootElement,
      TCanvasElement,
      TOverlayHostElement
    >,
  ) => void;
  repaint: () => boolean;
  update: <
    TReadModel extends CanvasCellSourceReadModel,
    TReadContext,
  >(
    input: GridRendererRuntimeInput<TReadModel, TReadContext>,
  ) => GridRendererRuntimeModel;
}

export function createGridRuntime<
  TRootElement = unknown,
  TCanvasElement extends GridCanvasSurface = GridCanvasSurface,
  TOverlayHostElement = unknown,
>({
  getPixelRatio,
}: GridRuntimeOptions = {}): GridRuntime<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement
> {
  let canvasElement: TCanvasElement | null = null;
  let canvasSurfaceController: GridViewportCanvasSurfaceController | null = null;
  let overlayHostElement: TOverlayHostElement | null = null;
  let rendererModel: GridRendererRuntimeModel | null = null;
  let rootElement: TRootElement | null = null;
  let status: GridRuntimeStatus = "idle";

  const attachRootElement = (element: TRootElement | null) => {
    if (status === "disposed") return;
    rootElement = element;
  };
  const attachCanvasElement = (element: TCanvasElement | null) => {
    if (status === "disposed") return;
    canvasElement = element;
    canvasSurfaceController = element
      ? createGridViewportCanvasSurfaceController({
          canvas: element,
          getPixelRatio,
        })
      : null;
    repaint();
  };
  const attachOverlayHostElement = (element: TOverlayHostElement | null) => {
    if (status === "disposed") return;
    overlayHostElement = element;
  };

  return {
    attachCanvasElement,
    attachOverlayHostElement,
    attachRootElement,
    dispose: () => {
      canvasElement = null;
      canvasSurfaceController = null;
      overlayHostElement = null;
      rendererModel = null;
      rootElement = null;
      status = "disposed";
    },
    getRendererModel: () => rendererModel,
    getSnapshot: () => ({
      canvasElement,
      overlayHostElement,
      rendererModel,
      rootElement,
      status,
    }),
    mount: (input = {}) => {
      status = "mounted";
      attachRootElement(input.rootElement ?? null);
      attachCanvasElement(input.canvasElement ?? null);
      attachOverlayHostElement(input.overlayHostElement ?? null);
    },
    repaint,
    update: (input) => {
      assertNotDisposed(status);
      rendererModel = createGridRendererRuntimeModel(input);
      return rendererModel;
    },
  };

  function repaint(): boolean {
    if (!canvasSurfaceController || !rendererModel) return false;

    const model = rendererModel.viewportCanvasModel;
    canvasSurfaceController.paint({
      model,
      paintCacheKey: model.paintCacheKey,
    });
    return true;
  }
}

function assertNotDisposed(status: GridRuntimeStatus) {
  if (status === "disposed") {
    throw new Error("Cannot use a disposed grid runtime");
  }
}
