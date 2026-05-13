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
import type {
  GridRootSurfaceElementController,
} from "./grid-root-interaction-controller";
import type { CanvasCellSourceReadModel } from "./sheet-canvas-cell-model";

export type GridRuntimeStatus = "idle" | "mounted" | "disposed";
export type GridRuntimeRepaintCallback = () => void;
export type GridRuntimeRepaintCancel = () => void;
export type GridRuntimeRepaintScheduler = (
  callback: GridRuntimeRepaintCallback,
) => GridRuntimeRepaintCancel;
export type GridRuntimeSurfaceController<
  TPointerEvent = unknown,
  TMouseEvent = unknown,
  TWindowPointerEvent = unknown,
> = GridRootSurfaceElementController<
  TPointerEvent,
  TMouseEvent,
  TWindowPointerEvent
>;

type GridRuntimeCanvasEventType =
  | "contextmenu"
  | "dblclick"
  | "pointerdown"
  | "pointerleave"
  | "pointermove";
type GridRuntimeCanvasEventListener = (event: unknown) => void;

interface GridRuntimeCanvasEventTarget {
  addEventListener: (
    type: GridRuntimeCanvasEventType,
    listener: GridRuntimeCanvasEventListener,
  ) => void;
  removeEventListener: (
    type: GridRuntimeCanvasEventType,
    listener: GridRuntimeCanvasEventListener,
  ) => void;
  style?: {
    cursor: string;
  };
}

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
  scheduleRepaint?: GridRuntimeRepaintScheduler;
}

export interface GridRuntime<
  TRootElement = unknown,
  TCanvasElement extends GridCanvasSurface = GridCanvasSurface,
  TOverlayHostElement = unknown,
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
> {
  attachCanvasElement: (element: TCanvasElement | null) => void;
  attachOverlayHostElement: (element: TOverlayHostElement | null) => void;
  attachRootElement: (element: TRootElement | null) => void;
  attachSurfaceController: (
    controller: GridRuntimeSurfaceController<
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ) => void;
  dispose: () => void;
  flushScheduledRepaint: () => boolean;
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
  TCanvasPointerEvent = unknown,
  TCanvasMouseEvent = unknown,
  TWindowPointerEvent = unknown,
>({
  getPixelRatio,
  scheduleRepaint,
}: GridRuntimeOptions = {}): GridRuntime<
  TRootElement,
  TCanvasElement,
  TOverlayHostElement,
  TCanvasPointerEvent,
  TCanvasMouseEvent,
  TWindowPointerEvent
> {
  let canvasElement: TCanvasElement | null = null;
  let canvasSurfaceController: GridViewportCanvasSurfaceController | null = null;
  let detachCanvasSurfaceListeners: (() => void) | null = null;
  let overlayHostElement: TOverlayHostElement | null = null;
  let repaintRequested = false;
  let rendererModel: GridRendererRuntimeModel | null = null;
  let rootElement: TRootElement | null = null;
  let scheduledRepaintCancel: GridRuntimeRepaintCancel | null = null;
  let status: GridRuntimeStatus = "idle";
  let surfaceController: GridRuntimeSurfaceController<
    TCanvasPointerEvent,
    TCanvasMouseEvent,
    TWindowPointerEvent
  > | null = null;

  const attachRootElement = (element: TRootElement | null) => {
    if (status === "disposed") return;
    rootElement = element;
  };
  const attachCanvasElement = (element: TCanvasElement | null) => {
    if (status === "disposed") return;
    detachCanvasSurfaceListeners?.();
    detachCanvasSurfaceListeners = null;
    clearCanvasSurfaceCursor();
    canvasElement = element;
    canvasSurfaceController = element
      ? createGridViewportCanvasSurfaceController({
          canvas: element,
          getPixelRatio,
        })
      : null;
    bindCanvasSurfaceListeners();
    requestRepaint();
  };
  const attachOverlayHostElement = (element: TOverlayHostElement | null) => {
    if (status === "disposed") return;
    overlayHostElement = element;
  };
  const attachSurfaceController = (
    controller: GridRuntimeSurfaceController<
      TCanvasPointerEvent,
      TCanvasMouseEvent,
      TWindowPointerEvent
    > | null,
  ) => {
    if (status === "disposed") return;
    surfaceController = controller;
    bindCanvasSurfaceListeners();
  };

  return {
    attachCanvasElement,
    attachOverlayHostElement,
    attachRootElement,
    attachSurfaceController,
    dispose: () => {
      cancelScheduledRepaint();
      detachCanvasSurfaceListeners?.();
      detachCanvasSurfaceListeners = null;
      clearCanvasSurfaceCursor();
      canvasElement = null;
      canvasSurfaceController = null;
      overlayHostElement = null;
      rendererModel = null;
      rootElement = null;
      status = "disposed";
      surfaceController = null;
    },
    flushScheduledRepaint,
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
      requestRepaint();
      return rendererModel;
    },
  };

  function requestRepaint(): boolean {
    if (!canvasSurfaceController || !rendererModel) return false;
    repaintRequested = true;
    if (scheduledRepaintCancel) return true;

    if (!scheduleRepaint) {
      return flushScheduledRepaint();
    }

    scheduledRepaintCancel = scheduleRepaint(() => {
      scheduledRepaintCancel = null;
      flushScheduledRepaint();
    });
    return true;
  }

  function flushScheduledRepaint(): boolean {
    if (scheduledRepaintCancel) {
      const cancel = scheduledRepaintCancel;
      scheduledRepaintCancel = null;
      cancel();
    }

    if (!repaintRequested) return false;
    repaintRequested = false;
    return repaint();
  }

  function repaint(): boolean {
    if (!canvasSurfaceController || !rendererModel) return false;

    const model = rendererModel.viewportCanvasModel;
    canvasSurfaceController.paint({
      model,
      paintCacheKey: model.paintCacheKey,
    });
    return true;
  }

  function bindCanvasSurfaceListeners(): void {
    detachCanvasSurfaceListeners?.();
    detachCanvasSurfaceListeners = null;
    syncCanvasSurfaceCursor();

    const target = getCanvasEventTarget(canvasElement);
    if (!target || !surfaceController) return;

    const controller = surfaceController;
    const listeners: readonly [
      GridRuntimeCanvasEventType,
      GridRuntimeCanvasEventListener,
    ][] = [
      [
        "pointerdown",
        (event) => controller.onPointerDown(event as TCanvasPointerEvent),
      ],
      [
        "pointermove",
        (event) => controller.onPointerMove(event as TCanvasPointerEvent),
      ],
      [
        "pointerleave",
        (event) => controller.onPointerLeave(event as TCanvasPointerEvent),
      ],
      [
        "dblclick",
        (event) => controller.onDoubleClick(event as TCanvasMouseEvent),
      ],
      [
        "contextmenu",
        (event) => controller.onContextMenu(event as TCanvasMouseEvent),
      ],
    ];

    for (const [type, listener] of listeners) {
      target.addEventListener(type, listener);
    }

    detachCanvasSurfaceListeners = () => {
      for (const [type, listener] of listeners) {
        target.removeEventListener(type, listener);
      }
    };
  }

  function cancelScheduledRepaint(): void {
    scheduledRepaintCancel?.();
    scheduledRepaintCancel = null;
    repaintRequested = false;
  }

  function clearCanvasSurfaceCursor(): void {
    const target = getCanvasEventTarget(canvasElement);
    if (target?.style) {
      target.style.cursor = "";
    }
  }

  function syncCanvasSurfaceCursor(): void {
    const target = getCanvasEventTarget(canvasElement);
    if (target?.style) {
      target.style.cursor = surfaceController?.surfaceCursor ?? "";
    }
  }
}

function assertNotDisposed(status: GridRuntimeStatus) {
  if (status === "disposed") {
    throw new Error("Cannot use a disposed grid runtime");
  }
}

function getCanvasEventTarget(
  element: GridCanvasSurface | null,
): GridRuntimeCanvasEventTarget | null {
  const candidate = element as Partial<GridRuntimeCanvasEventTarget> | null;
  if (
    !candidate
    || typeof candidate.addEventListener !== "function"
    || typeof candidate.removeEventListener !== "function"
  ) {
    return null;
  }

  return candidate as GridRuntimeCanvasEventTarget;
}
