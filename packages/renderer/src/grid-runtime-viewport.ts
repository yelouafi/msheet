import {
  type GridRootViewportStateUpdate,
  type GridRootViewportStateUpdater,
} from "./grid-root-viewport-controller";
import type {
  GridRuntimeEventListener,
  GridRuntimeGlobalEventTargetProvider,
} from "./grid-runtime-event-target";
import {
  createGridViewportState,
  type GridViewportSizeSnapshot,
  type GridViewportState,
} from "./grid-viewport-state";

export type GridRuntimeViewportFallbackSizeProvider =
  () => GridViewportSizeSnapshot;

export interface GridRuntimeViewportSizeController {
  applySize: (size: GridViewportSizeSnapshot) => void;
}

export interface GridRuntimeViewportMeasurementHost {
  getBoundingClientRect: () => GridRuntimeViewportMeasurementRect;
}

export interface GridRuntimeViewportMeasurementRect {
  height: number;
  left?: number;
  top?: number;
  width: number;
}

export interface GridRuntimeViewportController {
  applyMeasuredViewportSize: (
    controller: GridRuntimeViewportSizeController,
    options?: {
      notify?: boolean;
    },
  ) => void;
  attachSizeController: (input: {
    controller: GridRuntimeViewportSizeController | null;
    force?: boolean;
    measure?: boolean;
  }) => void;
  dispose: () => void;
  getViewportFallbackSize: () => GridViewportSizeSnapshot;
  getViewportState: () => GridViewportState;
  measureViewportSize: () => GridViewportSizeSnapshot | null;
  runWithChangeListenerSuppressed: <T>(run: () => T) => T;
  setViewportChangeListener: (listener: (() => void) | null) => void;
  updateViewportState: GridRootViewportStateUpdater;
}

export interface GridRuntimeViewportControllerInput {
  getGlobalEventTarget?: GridRuntimeGlobalEventTargetProvider;
  getRootElement: () => unknown;
  getViewportFallbackSize?: GridRuntimeViewportFallbackSizeProvider;
  isDisposed?: () => boolean;
}

export function createGridRuntimeViewportController({
  getGlobalEventTarget,
  getRootElement,
  getViewportFallbackSize = getDefaultViewportFallbackSize,
  isDisposed = () => false,
}: GridRuntimeViewportControllerInput): GridRuntimeViewportController {
  let detachViewportSizeListeners: (() => void) | null = null;
  let viewportChangeListener: (() => void) | null = null;
  let viewportChangeListenerSuppressed = false;
  let viewportSizeController: GridRuntimeViewportSizeController | null = null;
  let viewportState = createGridViewportState();

  const measureViewportSize = (): GridViewportSizeSnapshot | null => {
    const host = getGridRuntimeViewportMeasurementHost(getRootElement());
    if (!host) return null;

    const rect = host.getBoundingClientRect();
    return {
      height: rect.height,
      width: rect.width,
    };
  };

  const runWithChangeListenerSuppressed = <T>(run: () => T): T => {
    const previous = viewportChangeListenerSuppressed;
    viewportChangeListenerSuppressed = true;
    try {
      return run();
    } finally {
      viewportChangeListenerSuppressed = previous;
    }
  };

  const applyMeasuredViewportSize = (
    controller: GridRuntimeViewportSizeController,
    {
      notify = true,
    }: {
      notify?: boolean;
    } = {},
  ): void => {
    const size = measureViewportSize();
    if (!size) return;

    if (notify) {
      controller.applySize(size);
      return;
    }

    runWithChangeListenerSuppressed(() => {
      controller.applySize(size);
    });
  };

  const bindViewportSizeListeners = ({
    measure = true,
  }: {
    measure?: boolean;
  } = {}): void => {
    detachViewportSizeListeners?.();
    detachViewportSizeListeners = null;

    const controller = viewportSizeController;
    if (!controller) return;

    if (measure) {
      applyMeasuredViewportSize(controller);
    }

    const windowTarget = getGlobalEventTarget?.("window");
    if (!windowTarget) return;

    const resizeListener: GridRuntimeEventListener = () => {
      applyMeasuredViewportSize(controller);
    };
    windowTarget.addEventListener("resize", resizeListener);
    detachViewportSizeListeners = () => {
      windowTarget.removeEventListener("resize", resizeListener);
    };
  };

  return {
    applyMeasuredViewportSize,
    attachSizeController: ({
      controller,
      force = false,
      measure = true,
    }) => {
      if (isDisposed()) return;
      if (!force && viewportSizeController === controller) return;

      viewportSizeController = controller;
      bindViewportSizeListeners({ measure });
    },
    dispose: () => {
      detachViewportSizeListeners?.();
      detachViewportSizeListeners = null;
      viewportChangeListener = null;
      viewportChangeListenerSuppressed = false;
      viewportSizeController = null;
      viewportState = createGridViewportState();
    },
    getViewportFallbackSize,
    getViewportState: () => viewportState,
    measureViewportSize,
    runWithChangeListenerSuppressed,
    setViewportChangeListener: (listener) => {
      viewportChangeListener = listener;
    },
    updateViewportState: (update: GridRootViewportStateUpdate) => {
      if (isDisposed()) return;
      const next = update(viewportState);
      if (isSameRuntimeViewportState(viewportState, next)) return;

      viewportState = next;
      if (!viewportChangeListenerSuppressed) {
        viewportChangeListener?.();
      }
    },
  };
}

export function getGridRuntimeViewportMeasurementHost(
  element: unknown,
): GridRuntimeViewportMeasurementHost | null {
  const candidate =
    element as Partial<GridRuntimeViewportMeasurementHost> | null;
  if (
    !candidate
    || typeof candidate.getBoundingClientRect !== "function"
  ) {
    return null;
  }

  return candidate as GridRuntimeViewportMeasurementHost;
}

function getDefaultViewportFallbackSize(): GridViewportSizeSnapshot {
  return {
    height: 0,
    width: 0,
  };
}

function isSameRuntimeViewportState(
  a: GridViewportState,
  b: GridViewportState,
): boolean {
  return a.height === b.height
    && a.scrollLeft === b.scrollLeft
    && a.scrollTop === b.scrollTop
    && a.width === b.width;
}
