import {
  useCallback,
  useLayoutEffect,
  useMemo,
  useRef,
  type RefObject,
} from "react";
import {
  createGridRuntime,
  type GridRuntime,
} from "./spreadsheet-ui-renderer";
import type {
  GridRootSurfaceMouseEvent,
  GridRootSurfacePointerEvent,
} from "./grid-root-interaction-types";

export type SpreadsheetGridRuntime = GridRuntime<
  HTMLDivElement,
  HTMLCanvasElement,
  HTMLElement,
  GridRootSurfacePointerEvent,
  GridRootSurfaceMouseEvent,
  PointerEvent
>;

interface UseGridRuntimeInput {
  gridRef: RefObject<HTMLDivElement | null>;
}

export function useGridRuntime({
  gridRef,
}: UseGridRuntimeInput) {
  const runtime = useMemo<SpreadsheetGridRuntime>(
    () =>
      createGridRuntime<
        HTMLDivElement,
        HTMLCanvasElement,
        HTMLElement,
        GridRootSurfacePointerEvent,
        GridRootSurfaceMouseEvent,
        PointerEvent
      >({
        getPixelRatio: getCanvasPixelRatio,
        scheduleRepaint: scheduleCanvasRepaint,
      }),
    [],
  );
  const canvasElementRef = useRef<HTMLCanvasElement | null>(null);
  const attachCanvasElement = useCallback(
    (canvas: HTMLCanvasElement | null) => {
      canvasElementRef.current = canvas;
      runtime.attachCanvasElement(canvas);
    },
    [runtime],
  );

  useLayoutEffect(() => {
    runtime.mount({
      canvasElement: canvasElementRef.current,
      rootElement: gridRef.current,
    });

    return () => {
      runtime.dispose();
    };
  }, [gridRef, runtime]);

  return {
    attachCanvasElement,
    runtime,
  };
}

function getCanvasPixelRatio(): number {
  return globalThis.window?.devicePixelRatio || 1;
}

function scheduleCanvasRepaint(callback: () => void): () => void {
  let cancelled = false;
  const run = () => {
    if (!cancelled) {
      callback();
    }
  };

  if (typeof globalThis.queueMicrotask === "function") {
    globalThis.queueMicrotask(run);
  } else {
    Promise.resolve().then(run);
  }

  return () => {
    cancelled = true;
  };
}
