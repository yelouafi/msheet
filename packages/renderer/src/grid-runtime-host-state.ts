import type { GridCanvasSurface } from "./canvas";
import type { GridRendererRuntimeModel } from "./grid-renderer-runtime";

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

export interface GridRuntimeHostState<
  TRootElement,
  TCanvasElement extends GridCanvasSurface,
  TOverlayHostElement,
> {
  attachCanvasElement: (element: TCanvasElement | null) => void;
  attachOverlayHostElement: (element: TOverlayHostElement | null) => void;
  attachRootElement: (element: TRootElement | null) => boolean;
  clear: () => void;
  getCanvasElement: () => TCanvasElement | null;
  getOverlayHostElement: () => TOverlayHostElement | null;
  getRootElement: () => TRootElement | null;
  getSnapshot: (
    rendererModel: GridRendererRuntimeModel | null,
    status: GridRuntimeStatus,
  ) => GridRuntimeSnapshot<
    TRootElement,
    TCanvasElement,
    TOverlayHostElement
  >;
}

export function createGridRuntimeHostState<
  TRootElement,
  TCanvasElement extends GridCanvasSurface,
  TOverlayHostElement,
>(): GridRuntimeHostState<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement
> {
  let canvasElement: TCanvasElement | null = null;
  let overlayHostElement: TOverlayHostElement | null = null;
  let rootElement: TRootElement | null = null;

  return {
    attachCanvasElement: (element) => {
      canvasElement = element;
    },
    attachOverlayHostElement: (element) => {
      overlayHostElement = element;
    },
    attachRootElement: (element) => {
      const changed = rootElement !== element;
      rootElement = element;
      return changed;
    },
    clear: () => {
      canvasElement = null;
      overlayHostElement = null;
      rootElement = null;
    },
    getCanvasElement: () => canvasElement,
    getOverlayHostElement: () => overlayHostElement,
    getRootElement: () => rootElement,
    getSnapshot: (rendererModel, status) => ({
      canvasElement,
      overlayHostElement,
      rendererModel,
      rootElement,
      status,
    }),
  };
}
